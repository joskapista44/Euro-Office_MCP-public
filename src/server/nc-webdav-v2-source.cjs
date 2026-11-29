'use strict';

/**
 * GH #429: the broker's nc-webdav-broker-v2 'get' op, by fileId -- LIVE-measured in production:
 * 200, 778 ms, byte-identical to the existing path-based nc_webdav GET, with the caller's OWN
 * token; NO new broker capability needed. This module mirrors broker-config-source.cjs's own
 * construction and token-reading pattern exactly, as a SEPARATE, self-contained client -- it does
 * not extend that module's product_ocs_config path, and it is used for exactly one capability:
 * read_core_properties's own stored-core.xml read, directly in read-tools.cjs's readOnce (NOT
 * through docx adapter.cjs's enrichObservation hook -- see readOnce's own comment for why).
 *
 * The v2 endpoint's URL is DERIVED from the SAME broker host as the existing configSource (same
 * host, no new secret) -- only the path differs (nc-webdav-broker-v2.ts:411: default instance
 * 'production' when the caller omits it).
 */

const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const FILE_ID = /^[0-9]{1,20}$/;
const LOOPBACK_URL = /^https?:\/\/(127\.0\.0\.1|localhost)(:\d+)?\//;

const refusal = (code, detail) => ({ ok: false, code, detail: detail || null });

/** the v2 endpoint's own path, on the SAME host as the configured broker URL -- never a separate host/port. */
function v2UrlOf(brokerUrl) {
  return new URL('/api/nc-webdav-broker-v2', brokerUrl).toString();
}

/**
 * createNcWebdavV2Source({ brokerUrl, instance, env, fetchImpl, readToken, timeoutMs })
 *   brokerUrl  the SAME loopback broker.url the product's configSource already uses
 *   instance   the broker instance name (default 'production')
 *   env        EURO_OFFICE_MCP_TOKEN_PATH, else ~/.agent-token (the consumer UID's OWN agent token)
 *   fetchImpl / readToken: test seams.
 * -> { kind, readPackage(fileId) -> { ok:true, bytes } | refusal (never throws) }
 */
function createNcWebdavV2Source({ brokerUrl, instance = 'production', env = process.env, fetchImpl = (...a) => globalThis.fetch(...a), readToken = null, timeoutMs = 30000 } = {}) {
  const tokenPath = env.EURO_OFFICE_MCP_TOKEN_PATH || path.join(os.homedir(), '.agent-token');
  const token = readToken || (() => fs.readFileSync(tokenPath, 'utf8').trim());

  async function readPackage(fileId) {
    // Bridge /11 U19 (kod-olvasas): a '/api/nc-webdav-broker-v2'
    // HTTP ut NEM olvassa a body `instance` mezojet (nc-webdav-broker-v2.ts own `callerInstanceId` --
    // CSAK a HTTP-nelkuli belepesi pont, `runNcWebdavV2ForPrincipal`, allithatja, "a HTTP-ut SOHA nem
    // allitja") -- tehat egy nem-production `instance`-szal konstrualt forras ITT MINDIG a PRODUCTION
    // Nextcloud-ot kerdezte volna meg, egy MASIK instance (pl. egy teszt-peldany) fileId-szamaval. Ez nem
    // csak "nem mukodik": CROSS-INSTANCE adatolvasasi kockazat (a production-on epp azt a fileId-t
    // viselo, TELJESEN MAS fajlt kaphatna vissza, vagy egy veletlen 200-at egy jogosulatlan fajlra).
    // A JAVITAS SZANDEKOSAN NEM a hianyzo instance-utvonal potlasa (az euro-broker instance-tudatos
    // 'nc_webdav' opja KIZAROLAG path-ot fogad el, fileId-t SOHA -- euro-broker.ts validateEuroBrokerNcWebdavBody,
    // nincs `fileId` mezo a tipusban -- es a fileId->path visszafejtesnek SEMMILYEN instance-tudatos
    // utja nincs a mai kodban, a v2 'list'/statFile() op UGYANEZEN HTTP-uton megy, tehat UGYANEZZEL a
    // hibaval; dashboard-oldali uj vegpont kellene, az NEM ez a repo). A biztonsagos,
    // EBBEN A REPOBAN elvegezheto lepes: nevesitett, azonnali ELUTASITAS nem-production instance-ra,
    // MIELOTT egyetlen HTTP-hivas is elmenne -- a production-ut (a leggyakoribb, es az EGYETLEN ma
    // valosagban hasznalt instance-ertek) bajtra erintetlen.
    if (instance !== 'production') return refusal('BROKER_REQUEST_INVALID', `nc-webdav-broker-v2 GET is production-only (the HTTP route ignores the instance field) -- refusing rather than risking a cross-instance read for instance=${JSON.stringify(instance)}`);
    if (typeof brokerUrl !== 'string' || !LOOPBACK_URL.test(brokerUrl)) return refusal('BROKER_REQUEST_INVALID', 'no loopback broker configured');
    const id = typeof fileId === 'number' ? String(fileId) : fileId;
    if (typeof id !== 'string' || !FILE_ID.test(id)) return refusal('BROKER_REQUEST_INVALID', 'fileId must be a numeric string');
    let bearer;
    try { bearer = token(); } catch { return refusal('CONTROLLED_ACCESS_ERROR', 'the agent identity (own token) is unavailable'); }
    if (!bearer) return refusal('CONTROLLED_ACCESS_ERROR', 'the agent identity (own token) is unavailable');

    let status;
    let body;
    try {
      const r = await fetchImpl(v2UrlOf(brokerUrl), {
        method: 'POST',
        headers: { Authorization: `Bearer ${bearer}`, 'Content-Type': 'application/json' },
        // the ONLY fields: no user/uid/requester/credential -- the broker derives the requester from the token
        body: JSON.stringify({ op: 'get', instance, fileId: id }),
        signal: AbortSignal.timeout(timeoutMs),
      });
      status = r.status;
      body = await r.json().catch(() => null);
    } catch (err) {
      const timedOut = err && (err.name === 'TimeoutError' || err.name === 'AbortError');
      return refusal('BROKER_UNAVAILABLE', timedOut ? 'the broker did not answer in time' : 'the broker did not answer');
    }

    if (status === 200) {
      // The broker's own 'get' op nests the payload under `result`: { ok:true, result:{ status,
      // contentBase64, size, totalSize? } } -- `result.status` is the UNDERLYING NC webdav GET's
      // own status, distinct from this HTTP response's `status` above (measured against the
      // broker's own source, src/web/nc-webdav-broker-v2.ts; also nc-webdav-broker-v2-run.ts and
      // -body-cap.ts for the get-shape itself).
      if (!body || body.ok !== true || !body.result || typeof body.result.contentBase64 !== 'string') return refusal('BROKER_RESPONSE_INVALID', 'malformed broker answer');
      if (body.result.status !== 200) return refusal('BROKER_RESPONSE_INVALID', `broker's own webdav GET returned status ${body.result.status}`);
      let bytes;
      try { bytes = Buffer.from(body.result.contentBase64, 'base64'); } catch (err) { return refusal('BROKER_RESPONSE_INVALID', `contentBase64 decode failed: ${err.message}`); }
      return { ok: true, bytes };
    }
    const code = body && typeof body.code === 'string' ? body.code : null;
    if (status === 401) return refusal('CONTROLLED_ACCESS_ERROR', 'the agent token was not accepted');
    if (status === 403) return refusal('ACCESS_DENIED', code ? `broker ${code}` : 'broker denied the request');
    if (status === 404) return refusal('NOT_FOUND', code ? `broker ${code}` : 'the file was not found');
    if (status >= 500) return refusal('BROKER_UNAVAILABLE', `broker HTTP ${status}${code ? ` ${code}` : ''}`);
    return refusal('BROKER_RESPONSE_INVALID', `unrecognised broker answer: HTTP ${status}${code ? ` ${code}` : ''}`);
  }

  // ---- GH #497 U2: the in-place write-back side -- the SAME broker, the SAME own token, the broker's EXISTING v2 ops ('list', 'put' with overwrite + ifMatchEtag) and the EXISTING path-based
  // 'nc_webdav' PROPFIND (propfindKind 'fileid'); no new broker capability. Every method returns a value, never throws: { ok:false, code, detail } is the refusal.

  async function brokerPost(url, payload) {
    let bearer;
    try { bearer = token(); } catch { return { ok: false, code: 'CONTROLLED_ACCESS_ERROR', detail: 'the agent identity (own token) is unavailable' }; }
    if (!bearer) return { ok: false, code: 'CONTROLLED_ACCESS_ERROR', detail: 'the agent identity (own token) is unavailable' };
    try {
      const r = await fetchImpl(url, { method: 'POST', headers: { Authorization: `Bearer ${bearer}`, 'Content-Type': 'application/json' }, body: JSON.stringify({ instance, ...payload }), signal: AbortSignal.timeout(timeoutMs) });
      const body = await r.json().catch(() => null);
      return { ok: true, http: r.status, body };
    } catch (err) {
      return { ok: false, code: 'BROKER_UNAVAILABLE', detail: err && (err.name === 'TimeoutError' || err.name === 'AbortError') ? 'the broker did not answer in time' : 'the broker did not answer' };
    }
  }
  const brokerOk = () => typeof brokerUrl === 'string' && LOOPBACK_URL.test(brokerUrl);
  const idOk = v => { const id = typeof v === 'number' ? String(v) : v; return typeof id === 'string' && FILE_ID.test(id) ? id : null; };

  // Bridge /11 U20 (follow-up to U19's readPackage guard, named caller: docx-linked-image-restore-step.cjs's
  // restoreLinkedImagesAfterWrite -- GH #497 U2 post-save step, reachable with a non-production `source`):
  // statFile/listFolder/putInPlace ALL go through the SAME v2UrlOf(brokerUrl) HTTP route as readPackage,
  // which never reads the body's `instance` field -- the identical cross-instance risk. resolveFolderFileId
  // is NOT guarded: it already posts to the plain `brokerUrl` (the instance-aware 'nc_webdav' op), unaffected.
  const nonProductionInstanceRefusal = () => refusal('BROKER_REQUEST_INVALID', `nc-webdav-broker-v2 is production-only (the HTTP route ignores the instance field) -- refusing rather than risking a cross-instance read/write for instance=${JSON.stringify(instance)}`);

  /** the file's own PROPFIND row (v2 'list' on the FILE's fileId): { name, href, etag, fileId } */
  async function statFile(fileId) {
    if (instance !== 'production') return nonProductionInstanceRefusal();
    const id = idOk(fileId); if (!brokerOk() || !id) return refusal('BROKER_REQUEST_INVALID', 'no loopback broker / non-numeric fileId');
    const r = await brokerPost(v2UrlOf(brokerUrl), { op: 'list', fileId: id });
    if (!r.ok) return r;
    if (r.http !== 200 || !r.body || r.body.ok !== true || !r.body.result || typeof r.body.result.body !== 'string') return refusal('BROKER_RESPONSE_INVALID', `list: HTTP ${r.http}${r.body && r.body.code ? ` ${r.body.code}` : ''}`);
    const row = propfindRows(r.body.result.body)[0];
    if (!row || !row.name || !row.href) return refusal('BROKER_RESPONSE_INVALID', 'list: no usable row');
    return { ok: true, ...row };
  }
  /** the rows of a folder (v2 'list' on the FOLDER's fileId): [{ name, href, etag, fileId }] (the folder's own row first) */
  async function listFolder(parentFileId) {
    if (instance !== 'production') return nonProductionInstanceRefusal();
    const id = idOk(parentFileId); if (!brokerOk() || !id) return refusal('BROKER_REQUEST_INVALID', 'no loopback broker / non-numeric fileId');
    const r = await brokerPost(v2UrlOf(brokerUrl), { op: 'list', fileId: id });
    if (!r.ok) return r;
    if (r.http !== 200 || !r.body || r.body.ok !== true || !r.body.result || typeof r.body.result.body !== 'string') return refusal('BROKER_RESPONSE_INVALID', `list: HTTP ${r.http}${r.body && r.body.code ? ` ${r.body.code}` : ''}`);
    return { ok: true, rows: propfindRows(r.body.result.body) };
  }
  /** a folder's fileId by its user-root-relative PATH: the EXISTING nc_webdav PROPFIND, propfindKind 'fileid' */
  async function resolveFolderFileId(folderPath) {
    if (!brokerOk() || typeof folderPath !== 'string') return refusal('BROKER_REQUEST_INVALID', 'no loopback broker / no path');
    const r = await brokerPost(brokerUrl, { op: 'nc_webdav', root: 'files', method: 'PROPFIND', propfindKind: 'fileid', path: folderPath });
    if (!r.ok) return r;
    const id = r.body && idOk(r.body.fileid);
    if (r.http !== 200 || !id) return refusal('NOT_FOUND', `the folder's fileId could not be resolved (HTTP ${r.http}${r.body && r.body.code ? ` ${r.body.code}` : ''})`);
    return { ok: true, fileId: id };
  }
  /** the in-place put: overwrite:true + ifMatchEtag (a QUOTED entity-tag, RFC 9110) -> { ok, http, code, detail, etag } (a refused put is a RESULT: 423 locked / 412 stale are the caller's to read) */
  async function putInPlace({ parentFileId, name, bytes, ifMatchEtag }) {
    if (instance !== 'production') return { ok: false, http: null, ...nonProductionInstanceRefusal() };
    const pid = idOk(parentFileId); if (!brokerOk() || !pid || typeof name !== 'string' || !name || !Buffer.isBuffer(bytes) || typeof ifMatchEtag !== 'string' || !ifMatchEtag) return { ok: false, http: null, code: 'BROKER_REQUEST_INVALID', detail: 'parentFileId / name / bytes / ifMatchEtag required' };
    const r = await brokerPost(v2UrlOf(brokerUrl), { op: 'put', parentFileId: pid, name, dataBase64: bytes.toString('base64'), overwrite: true, ifMatchEtag: quoteEtag(ifMatchEtag) });
    if (!r.ok) return { ok: false, http: null, code: r.code, detail: r.detail };
    const ok = r.http === 200 && r.body && r.body.ok === true;
    const detail = (r.body && (r.body.error || r.body.message)) || null;
    // the broker reports a Nextcloud refusal as HTTP 200 + code NC_WEBDAV_V2_PUT_NC_STATUS + "the Nextcloud rejected the put (HTTP 423)" (LIVE prod, GH #497 U2): the INNER status is what tells a lock (423) / a stale etag (412)
    // from a real refusal -- null when it cannot be parsed (and then NOT retryable, named by the caller)
    return { ok, http: r.http, ncStatus: ok ? null : ncStatusOf(detail), code: (r.body && r.body.code) || null, detail, etag: ok && r.body.result ? r.body.result.etag || null : null };
  }

  return { kind: 'BROKER_V2', readPackage, statFile, listFolder, resolveFolderFileId, putInPlace };
}

/** the Nextcloud status inside a broker put refusal text ("... (HTTP 423)"), or null */
function ncStatusOf(text) { const m = /\(HTTP (\d{3})\)/.exec(String(text || '')); return m ? Number(m[1]) : null; }
const { decodeXmlEntities: decodeXml } = require('../shared/xml-entities.cjs');
/** a QUOTED entity-tag: the PROPFIND listing may give the bare value, the broker sends ifMatchEtag verbatim (LIVE prod, GH #497 U1e) */
const quoteEtag = e => (/^(W\/)?".*"$/.test(e) ? e : `"${e}"`);
/** the rows of a PROPFIND multistatus: [{ href, name, fileId, etag }] (href percent-decoded) */
function propfindRows(xml) {
  const out = [];
  for (const r of String(xml || '').match(/<d:response\b[\s\S]*?<\/d:response>/g) || []) {
    const pick = tag => { const m = r.match(new RegExp(`<${tag}>([\\s\\S]*?)<\\/${tag}>`)); return m ? decodeXml(m[1]).trim() : null; };
    const href = pick('d:href'); let dec = href; try { dec = href === null ? null : decodeURIComponent(href); } catch { dec = href; }
    out.push({ href: dec, name: pick('d:displayname'), fileId: pick('oc:fileid'), etag: pick('d:getetag') });
  }
  return out;
}
/** `/remote.php/dav/files/<user>/A/B/f.docx` -> `A/B/f.docx` (the path the 'files' root of nc_webdav takes); null when the href is not under a user's files root (e.g. a shared/other mount) */
function filesRootRelativePath(href) {
  const m = String(href || '').match(/^\/remote\.php\/dav\/files\/[^/]+\/(.*)$/);
  return m ? m[1] : null;
}

module.exports = { createNcWebdavV2Source, v2UrlOf, ncStatusOf, propfindRows, filesRootRelativePath, quoteEtag };
