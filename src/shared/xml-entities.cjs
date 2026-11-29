'use strict';

/**
 * R3c: the XML predefined-entity decoders the DOCX adapter and the server modules carried as 20 byte-identical copies,
 * in FOUR deliberately different variants -- they are NOT interchangeable, and each caller keeps the one it had:
 *   unescapeXmlString              the five entities; a non-string argument throws (s.replace)
 *   decodeXmlEntities              the five entities after String(s): null -> 'null', undefined -> 'undefined'
 *   unescapeXmlOrEmpty             the five entities after String(x || ''): every falsy argument -> ''
 *   decodeXmlEntitiesAndCharRefs   decimal / hex character references (String.fromCodePoint: an out-of-range one
 *                                  throws RangeError), then the five entities, after String(s)
 * In every variant &amp; is replaced LAST, so "&amp;lt;" decodes once, to "&lt;".
 * (adapters/docx/shape-docpr-name-xml.cjs's decode replaces in another order and was left as it is: equivalent, not
 * the same text; adapters/xlsx/ooxml/point-data-label-reader.cjs's decodeEntities is a strict decoder -- different.)
 *
 * A src/shared/ module is a format-independent LEAF: it requires nothing under src/ (test/static/edges-rules.cjs).
 */

const unescapeXmlString = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, '\'').replace(/&amp;/g, '&');
const decodeXmlEntities = s => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
const unescapeXmlOrEmpty = x => String(x || '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
const decodeXmlEntitiesAndCharRefs = s => String(s)
  .replace(/&#x([0-9a-fA-F]+);/g, (_m, h) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (_m, d) => String.fromCodePoint(Number(d)))
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');

module.exports = { unescapeXmlString, decodeXmlEntities, unescapeXmlOrEmpty, decodeXmlEntitiesAndCharRefs };
