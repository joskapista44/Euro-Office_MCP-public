'use strict';

/**
 * GH #466 U1-G5: the `distances` field of set_image_wrap_distances / set_shape_wrap_distances -- ALL FOUR sides, integer EMU 0..14400000 (400 mm, the bound every other EMU field here uses); a missing side, an extra key, a
 * non-integer or an out-of-range value is a NAMED refusal at plan time (before any dispatch). Pure; shared by image.cjs and shape-edit.cjs.
 */

const KEYS = Object.freeze(['topEmu', 'bottomEmu', 'leftEmu', 'rightEmu']);
const MAX_EMU = 400 * 36000;

/** { distances: { topEmu, bottomEmu, leftEmu, rightEmu } } | { detail } */
function planWrapDistances(step, index) {
  const d = step.distances;
  if (!d || typeof d !== 'object' || Array.isArray(d)) return { detail: `step ${index}: ${step.intent} requires distances { ${KEYS.join(', ')} } (all four sides)` };
  const extra = Object.keys(d).filter(k => !KEYS.includes(k));
  if (extra.length) return { detail: `step ${index}: ${step.intent} distances.${extra[0]} is not a side (${KEYS.join(', ')})` };
  const missing = KEYS.filter(k => d[k] === undefined);
  if (missing.length) return { detail: `step ${index}: ${step.intent} distances needs all four sides -- missing ${missing.join(', ')}` };
  for (const k of KEYS) if (!Number.isInteger(d[k]) || d[k] < 0 || d[k] > MAX_EMU) return { detail: `step ${index}: ${step.intent} distances.${k} must be an integer 0..${MAX_EMU} (EMU)` };
  return { distances: Object.freeze({ topEmu: d.topEmu, bottomEmu: d.bottomEmu, leftEmu: d.leftEmu, rightEmu: d.rightEmu }) };
}

module.exports = { planWrapDistances, KEYS, MAX_EMU };
