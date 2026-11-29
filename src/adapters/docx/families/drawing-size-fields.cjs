'use strict';

/**
 * GH #466 U1-G2: the size fields of resize_shape / resize_chart. The whole-millimetre pair (widthMm + heightMm, the original contract, unchanged) OR an EMU pair
 * (widthEmu + heightEmu, additive) -- exactly ONE unit per step. Both units in one step is a NAMED refusal (never "the later one wins"); a half pair is refused too.
 * The EMU range is the EMU equivalent of the millimetre range (minMm * 36000 .. maxMm * 36000, integers).
 */

const EMU_PER_MM = 36000;
const SIZE_KEYS = Object.freeze(['widthMm', 'heightMm', 'widthEmu', 'heightEmu']);

/** { ok: true, widthEmu, heightEmu } | { ok: false, detail } */
function planDrawingSize(step, index, intent, minMm, maxMm) {
  const mm = ['widthMm', 'heightMm'].filter(k => step[k] !== undefined); const emu = ['widthEmu', 'heightEmu'].filter(k => step[k] !== undefined);
  if (mm.length && emu.length) return { ok: false, detail: `step ${index}: ${intent} takes the size in ONE unit -- widthMm + heightMm OR widthEmu + heightEmu, not both (got ${[...mm, ...emu].join(', ')})` };
  if (emu.length) {
    const lo = minMm * EMU_PER_MM; const hi = maxMm * EMU_PER_MM; const isEmu = v => Number.isInteger(v) && v >= lo && v <= hi;
    if (emu.length !== 2 || !isEmu(step.widthEmu) || !isEmu(step.heightEmu)) return { ok: false, detail: `step ${index}: ${intent} widthEmu / heightEmu must both be integers ${lo}..${hi} (EMU)` };
    return { ok: true, widthEmu: step.widthEmu, heightEmu: step.heightEmu };
  }
  const isMm = v => Number.isInteger(v) && v >= minMm && v <= maxMm;
  if (!isMm(step.widthMm) || !isMm(step.heightMm)) return { ok: false, detail: `step ${index}: ${intent} widthMm / heightMm must be integers ${minMm}..${maxMm} (or widthEmu / heightEmu, integers ${minMm * EMU_PER_MM}..${maxMm * EMU_PER_MM})` };
  return { ok: true, widthEmu: step.widthMm * EMU_PER_MM, heightEmu: step.heightMm * EMU_PER_MM };
}

module.exports = { planDrawingSize, SIZE_KEYS, EMU_PER_MM };
