'use strict';

/**
 * GH #420: the PAGE-SIDE content-control (w:sdt) read of the DOCX driver's readLive.
 * `readContentControlsInto` is injected into the callCommand body as its own SOURCE
 * (`CONTENT_CONTROLS_READ_CALL`), so it MUST stay self-contained: no outer variable, no require,
 * no regex literal with a backslash, no backtick / dollar-brace (the body is a template literal)
 * -- the SAME constraint docx-images-read.cjs's own header states and its own paragraph-text
 * trim already follows (a manual charCodeAt loop, not a `/[\r\n]+$/` regex).
 *
 * PUBLIC API only: doc.GetAllContentControls() + per control GetTag/GetAlias/GetLock/
 * GetClassType, and the TYPED value getters GH #420 U1 LIVE measured (prod /7, zero):
 * IsCheckBoxChecked() (checkbox -- throws "must be a checkbox" on any other type, caught, never
 * avoided by a pre-check: no independent "is this a checkbox" getter was found), IsDropDownList()
 * (dropdown), GetDate() (date picker). `type` is derived from these TYPED PROBE RESULTS, never
 * from the visible text (this card's own acceptance point: "a tipizalt getterek nevesitett
 * proba-eredmenyebol, ne a szovegbol").
 *
 * CONFIRMED (GH #420 U2 LIVE, zero, prod /7): GetPosInParent() returns a plain number (measured:
 * `9`) -- read directly below, reported as-is, never re-derived.
 *
 * CONFIRMED (GH #420 U2 round 2 LIVE, prod /7, via the two-level name-enumeration probe): a
 * dropdown's full item LIST, `GetDropdownList().GetListPr().ListItems` -- `[{DisplayText, Value}]`
 * -- read into `dropdownItems` below.
 *
 * NOT YET CONFIRMED, named here rather than guessed: which item is actually SELECTED. The SAME
 * `GetListPr()` object also carries a `LastValue` (measured: `-1` on an untouched control, so it
 * reads as an INDEX, but whether it reliably names "the selected item" once one actually IS
 * selected is unconfirmed) -- the next live round applies a selection in SETUP and reads this
 * back before `dropdownSelectedValue` is wired to it. Reports a named
 * 'UNOBSERVABLE:<reason>-not-yet-confirmed', never null (null would read as "genuinely absent",
 * which this is not) and never a guessed value.
 *
 * POSITION (inline only, for now): GetParentParagraph().GetText() -- the SAME paragraph-text join
 * every other per-paragraph projection in this driver uses (docx-images-read.cjs, docx-shapes-
 * read.cjs).
 */
function readContentControlsInto(doc, docInfo) {
  const unobservable = e => 'UNOBSERVABLE:' + String((e && e.message) || e).slice(0, 80);
  const str = v => (typeof v === 'string' ? v : null);
  try {
    if (!doc || typeof doc.GetAllContentControls !== 'function') { docInfo.contentControls = 'UNOBSERVABLE:no-GetAllContentControls'; return; }
    const controls = doc.GetAllContentControls() || [];
    docInfo.contentControls = controls.map(c => {
      let tag = null; let alias = null; let lock = null; let classType = null;
      try { tag = typeof c.GetTag === 'function' ? str(c.GetTag()) : null; } catch (e) { tag = unobservable(e); }
      try { alias = typeof c.GetAlias === 'function' ? str(c.GetAlias()) : null; } catch (e) { alias = unobservable(e); }
      try { lock = typeof c.GetLock === 'function' ? str(c.GetLock()) : null; } catch (e) { lock = unobservable(e); }
      try { classType = typeof c.GetClassType === 'function' ? str(c.GetClassType()) : null; } catch (e) { classType = unobservable(e); }

      // IsCheckBoxChecked() doubles as the TYPE PROBE: it throws on every non-checkbox control
      // (GH #420 U1 LIVE: "must be a checkbox"), caught here rather than pre-screened -- no
      // independent, side-effect-free "is this a checkbox" getter was found.
      let isCheckbox = false;
      let checkboxChecked = null;
      try {
        if (typeof c.IsCheckBoxChecked === 'function') { checkboxChecked = c.IsCheckBoxChecked(); isCheckbox = checkboxChecked === true || checkboxChecked === false; }
      } catch { isCheckbox = false; }

      let isDropdown = false;
      try { if (typeof c.IsDropDownList === 'function') isDropdown = c.IsDropDownList() === true; } catch { isDropdown = false; }

      // GH #420 U2 round 2 LIVE, prod /7: GetDropdownList().GetListPr().ListItems is a measured,
      // readable array of {DisplayText, Value} -- read directly, only for an actual dropdown.
      // GetListPr()'s OWN selected-item field (LastValue) is a SEPARATE, still-unconfirmed
      // question (dropdownSelectedValue below) -- this field is the item LIST only.
      let dropdownItems = null;
      if (isDropdown) {
        try {
          if (typeof c.GetDropdownList === 'function') {
            const dl = c.GetDropdownList();
            if (dl && typeof dl.GetListPr === 'function') {
              const listPr = dl.GetListPr();
              const items = listPr && Array.isArray(listPr.ListItems) ? listPr.ListItems : null;
              dropdownItems = items
                ? items.map(it => ({ displayText: str(it && it.DisplayText), value: str(it && it.Value) }))
                : unobservable('GetListPr-ListItems-not-an-array');
            } else { dropdownItems = 'UNOBSERVABLE:no-GetListPr'; }
          } else { dropdownItems = 'UNOBSERVABLE:no-GetDropdownList'; }
        } catch (e) { dropdownItems = unobservable(e); }
      }

      let isDate = false;
      let dateIso = null;
      if (!isCheckbox && !isDropdown) {
        try {
          if (typeof c.GetDate === 'function') {
            const dt = c.GetDate();
            if (dt && typeof dt.toISOString === 'function') { dateIso = dt.toISOString(); isDate = true; }
          }
        } catch { isDate = false; }
      }

      const type = isCheckbox ? 'checkbox' : (isDropdown ? 'dropdown' : (isDate ? 'date' : (classType === 'blockLvlSdt' ? 'block' : 'richText')));

      // GH #420 U2 round 16: the control's OWN text (never the containing paragraph's) --
      // needed to target ONE specific control among several in the same paragraph, or a
      // control that shares its paragraph with other plain text. `GetRange()` called with NO
      // ARGUMENTS on the inline control itself returns its own full-text range (the SAME
      // measured accessor paragraph-lookup.cjs's own inlineSdtContentRangeOf already uses,
      // confirmed LIVE: an inline content control has NEITHER GetContent NOR GetText of its
      // own). Scoped to richText only -- a typed control's own "text" (a checkbox glyph, a
      // date's displayed string) is not a meaningful rewrite target the SAME way, and is
      // already reported through its own typed field above.
      // GH #421 round 2 (the card's own U2 instruction): the SAME GetRange() read, now ALSO
      // scoped to a dropdown -- its own VISIBLE text is the ONLY measured way to tell which item
      // is selected (dropdownSelectedValue below); never guessed from GetListPr()'s own
      // unconfirmed LastValue.
      let text = null;
      if (classType === 'inlineLvlSdt' && (type === 'richText' || type === 'dropdown')) {
        try {
          if (typeof c.GetRange === 'function') {
            const r = c.GetRange();
            text = r ? String(r.GetText({ Numbering: false }) || '') : 'UNOBSERVABLE:no-range-returned';
          } else { text = 'UNOBSERVABLE:no-GetRange'; }
        } catch (e) { text = unobservable(e); }
      }
      // GH #421 round 2: the selected item is the ONE whose own DisplayText exactly equals the
      // control's own visible text above -- never GetListPr()'s LastValue (round 1's own
      // finding: unconfirmed whether it names the selected item once one actually is selected).
      // `value` is reported, falling back to `displayText` when an item carries no distinct
      // Value -- the SAME either-shape the write side (set_content_control_value) accepts, so a
      // caller's own round-trip (write a value, read it back) sees the same string either way.
      let dropdownSelectedValue = null;
      if (isDropdown) {
        if (Array.isArray(dropdownItems) && typeof text === 'string') {
          const match = dropdownItems.find(it => it && it.displayText === text);
          dropdownSelectedValue = match ? (match.value !== null && match.value !== '' ? match.value : match.displayText) : 'UNOBSERVABLE:dropdown-text-matches-no-item';
        } else {
          dropdownSelectedValue = 'UNOBSERVABLE:dropdown-text-matches-no-item';
        }
      }

      let paragraph = null;
      if (classType === 'inlineLvlSdt') {
        try {
          if (typeof c.GetParentParagraph === 'function') {
            const p = c.GetParentParagraph();
            if (p) {
              const t = String(p.GetText({ Numbering: false }));
              let n = t.length;
              while (n > 0 && (t.charCodeAt(n - 1) === 10 || t.charCodeAt(n - 1) === 13)) n -= 1;
              paragraph = t.slice(0, n);
            } else { paragraph = null; }
          } else { paragraph = 'UNOBSERVABLE:no-GetParentParagraph'; }
        } catch (e) { paragraph = unobservable(e); }
      }

      // GH #420 U2 LIVE, prod /7: GetPosInParent() measured a plain number (9) -- read
      // directly, reported as-is. Only attempted for a block-level control, the same scope the
      // UNOBSERVABLE placeholder below used before this was confirmed.
      let blockPosition = null;
      if (classType === 'blockLvlSdt') {
        try {
          if (typeof c.GetPosInParent === 'function') {
            const pos = c.GetPosInParent();
            blockPosition = typeof pos === 'number' ? pos : unobservable('GetPosInParent-returned-' + typeof pos);
          } else { blockPosition = 'UNOBSERVABLE:no-GetPosInParent'; }
        } catch (e) { blockPosition = unobservable(e); }
      }

      return {
        tag, alias, lock, classType, type,
        checkboxChecked: isCheckbox ? checkboxChecked : null,
        dropdownItems: isDropdown ? dropdownItems : null,
        dropdownSelectedValue: isDropdown ? dropdownSelectedValue : null,
        dateIso: isDate ? dateIso : null,
        text,
        paragraph,
        blockPosition,
      };
    });
  } catch (e) { docInfo.contentControls = unobservable(e); }
}

const CONTENT_CONTROLS_READ_CALL = `(${readContentControlsInto.toString()})(doc, docInfo);`;

module.exports = { readContentControlsInto, CONTENT_CONTROLS_READ_CALL };
