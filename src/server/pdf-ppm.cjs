'use strict';

/**
 * GH #462 U1 (design: docs/GH462-U0-VISUAL-DIFF-DESIGN-20261123.md sections 3.3 + 4): the PURE reader of the raster `pdftoppm` writes with NO format flag -- a binary PPM (P6, RGB) -- or with
 * `-gray` -- a PGM (P5). MEASURED (U0c M1 / P8): the header is `P6\n<W> <H>\n255\n`, then exactly W * H * 3 bytes; `-ppm` is NOT a pdftoppm flag, the default IS ppm.
 * No process is spawned here and nothing is guessed: a short or long payload, a maxval other than 255, a P1-P4 / P7 header or junk answers `{ error }` (the handler turns it into the named
 * refusal PPM_UNREADABLE) -- a decoder that guesses would be a silent wrong diff.
 */

const HEADER = /^(P5|P6)\s+(\d+)\s+(\d+)\s+(\d+)\s/;
const MAX_PIXELS = 100 * 1000 * 1000;   // a sanity bound (10 000 x 10 000), checked BEFORE the payload length is computed

/** Buffer -> { kind, w, h, ch, data } | { error } */
function readPnm(buf) {
  if (!Buffer.isBuffer(buf) || buf.length < 11) return { error: 'too-short' };
  const m = HEADER.exec(buf.subarray(0, 64).toString('latin1'));
  if (!m) return { error: 'bad-header' };
  const kind = m[1]; const w = Number(m[2]); const h = Number(m[3]); const maxval = Number(m[4]); const ch = kind === 'P6' ? 3 : 1;
  if (maxval !== 255 || w < 1 || h < 1) return { error: `unsupported-maxval-or-size:${maxval}:${w}x${h}` };
  if (w * h > MAX_PIXELS) return { error: `too-many-pixels:${w}x${h}` };
  const data = buf.subarray(m[0].length);
  if (data.length !== w * h * ch) return { error: `payload-length:${data.length}!=${w * h * ch}` };
  return { kind, w, h, ch, data };
}

/** the RGB triple of a pixel, grey replicated; null outside the image */
function pixelAt(img, x, y) {
  if (x < 0 || y < 0 || x >= img.w || y >= img.h) return null;
  const o = (y * img.w + x) * img.ch;
  return img.ch === 3 ? [img.data[o], img.data[o + 1], img.data[o + 2]] : [img.data[o], img.data[o], img.data[o]];
}

module.exports = { readPnm, pixelAt, MAX_PIXELS };
