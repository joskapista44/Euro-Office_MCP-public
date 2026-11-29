'use strict';

// Deterministic DOCX stored/live section projection helpers.
// Kept separate from the shared READ driver and transport path.
function distancesOf(doc, i) {
  const sd = doc && doc.sectionDistances; const live = doc && doc.sections ? doc.sections.length : null;
  if (sd === undefined) return {};
  if (typeof sd === 'string') return { headerDistance: sd, footerDistance: sd };
  if (!Array.isArray(sd) || sd.length !== live) { const g = `UNOBSERVABLE:section-distances-stored-count-differs: stored ${Array.isArray(sd) ? sd.length : 'none'}, live ${live}`; return { headerDistance: g, footerDistance: g }; }
  return { headerDistance: sd[i].headerDistance, footerDistance: sd[i].footerDistance };
}

function pageNumbersOf(doc, i) {
  const sp = doc && doc.sectionPageNumbers; const live = doc && doc.sections ? doc.sections.length : null;
  if (sp === undefined) return {};
  if (typeof sp === 'string') return { pageNumberStart: sp, pageNumberFormat: sp };
  if (!Array.isArray(sp) || sp.length !== live) { const g = `UNOBSERVABLE:section-page-numbers-stored-count-differs: stored ${Array.isArray(sp) ? sp.length : 'none'}, live ${live}`; return { pageNumberStart: g, pageNumberFormat: g }; }
  return { pageNumberStart: sp[i].start, pageNumberFormat: sp[i].format };
}

module.exports = { distancesOf, pageNumbersOf };
