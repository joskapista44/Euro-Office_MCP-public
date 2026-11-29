'use strict';

/**
 * R3c: the CRC-32 (IEEE 802.3, the zip / PNG checksum) of a byte array -- one definition for the stored-package writer
 * (adapters/docx/linked-image-restore.cjs) and the PNG encoder (server/png-write.cjs), which carried byte-identical
 * copies. Not zlib.crc32: that is newer than the lowest Node this product runs on.
 *
 * A src/shared/ module is a format-independent LEAF: it requires nothing under src/ (test/static/edges-rules.cjs).
 * The table is module-private and never exported: a Uint32Array cannot be frozen, so sharing it would share mutable state.
 */

const CRC_TABLE = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n += 1) { let c = n; for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(buf) { let c = 0xffffffff; for (let i = 0; i < buf.length; i += 1) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }

module.exports = { crc32 };
