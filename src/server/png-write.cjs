'use strict';

/**
 * GH #462 U1 (design section 3.9): a small PNG ENCODER for the diff artifacts -- 8-bit RGB, filter type 0 on every scanline, one IDAT, `zlib.deflateSync` and a TABLE CRC32 (no dependency, and no
 * reliance on `zlib.crc32`, which is newer than the lowest Node this product runs on). The images are for a HUMAN to look at; no verdict ever depends on them.
 */

const zlib = require('node:zlib');

const { crc32 } = require('../shared/crc32.cjs');
function chunk(type, data) {
  const len = Buffer.alloc(4); len.writeUInt32BE(data.length, 0);
  const td = Buffer.concat([Buffer.from(type, 'ascii'), data]);
  const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(td), 0);
  return Buffer.concat([len, td, crc]);
}

/** { w, h, rgb: Buffer (w * h * 3) } -> PNG Buffer; a size / length mismatch THROWS (a programmer error, never a silently cropped image) */
function encodePng({ w, h, rgb }) {
  if (!Number.isInteger(w) || !Number.isInteger(h) || w < 1 || h < 1) throw new Error(`png-write: bad size ${w}x${h}`);
  if (!Buffer.isBuffer(rgb) || rgb.length !== w * h * 3) throw new Error(`png-write: rgb length ${rgb && rgb.length} != ${w * h * 3}`);
  const raw = Buffer.alloc(h * (1 + w * 3));
  for (let y = 0; y < h; y += 1) { const o = y * (1 + w * 3); raw[o] = 0; rgb.copy(raw, o + 1, y * w * 3, (y + 1) * w * 3); }
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2; ihdr[10] = 0; ihdr[11] = 0; ihdr[12] = 0;
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', ihdr), chunk('IDAT', zlib.deflateSync(raw)), chunk('IEND', Buffer.alloc(0))]);
}

module.exports = { encodePng, crc32 };
