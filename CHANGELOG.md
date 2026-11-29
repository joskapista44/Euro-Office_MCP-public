# Changelog

This project follows [Semantic Versioning](https://semver.org/). Versions before 1.0.0 were internal.

## 2.0.0

**Compatibility note:** with the default profile (`full`), 2.0.0 is a drop-in replacement for 1.2.0. Every 1.2.0
tool, read operation and write intent is still offered, and every 1.2.0 input shape is still accepted (each 1.2.0 input
schema checked against 2.0.0: only widened -- new optional fields, more enum values, alternative selector forms);
nothing was removed or renamed.
The major version marks the modular architecture with selectable profiles and the bundled agent skills. A few writes
that 1.2.0 attempted are now refused by name before any change (safety changes, below). Upgrade notes:
[docs/MIGRATION-2.0.md](docs/MIGRATION-2.0.md).

### Architecture
- **Profiles:** `--profile full|docx|xlsx|core`. A profile selects the exposed tool set and the adapters a server
  process loads: the `xlsx` profile loads no DOCX adapter, the `docx` profile no XLSX adapter, `core` loads neither.
  The default stays `full`; an unknown profile is refused at startup. Profiles never change authorization.
- **Agent skills:** `skills/core/SKILL.md` (`euro-mcp-core`), `skills/docx/SKILL.md` (`euro-mcp-docx`) and
  `skills/xlsx/SKILL.md` (`euro-mcp-xlsx`) ship in the source tree and in the release artifact ([INSTALL.md](INSTALL.md) §9).
- **Skills served by the MCP:** `initialize` returns the skills of the selected profile as `instructions` (at most
  4096 characters per profile; the `full` profile carries the core skill and points to the format skills), and
  `resources/list` / `resources/read` return the full `SKILL.md` of each skill of the profile as
  `euro-office://skills/<core|docx|xlsx>`; `tools/list` is unchanged. The `skills/` folder remains for manual installation.
- The read and write tools were split into shared core modules and format modules, without changing the answers:
  the default-profile responses of a fixed 2 316-request corpus are byte-identical to the release before the split.

### Tools: 6 -> 19
- New read-only DOCX render and inspection tools: `docx_render_pdf`, `docx_rendered_lines`, `docx_rendered_objects`,
  `docx_table_render_geometry`, `docx_reference_map`, `docx_effective_fonts`, `docx_editable_objects`.
- New read-only PDF reference tools: `pdf_render_pages`, `pdf_page_geometry`, `pdf_compare_pages`,
  `pdf_graphics_inventory`, `pdf_table_geometry`, `pdf_chart_semantics`. A PDF is only read; an optional output is a
  new local file.

### Read operations and write intents
- `docx_read`: 12 -> 18 read operations (+ `read_charts`, `read_content_controls`, `read_core_properties`,
  `read_note_numbering`, `read_shapes`, `read_tracked_changes`).
- `docx_execute_task`: 46 -> 93 write intents, including:
  - tracked changes: `insert_text_tracked`, `delete_text_tracked`, `replace_text_tracked`, `accept_change`,
    `reject_change`, `accept_all_changes`, `reject_all_changes`;
  - comments, notes and links: `edit_comment`, `delete_comment`, `edit_footnote`, `edit_endnote`,
    `delete_footnote`, `delete_endnote`, `remove_link`, `remove_bookmark`, `insert_cross_reference`;
  - shapes, images, charts and groups: `set_shape_*`, `resize_shape`, `delete_shape`, `set_textbox_*`,
    `set_image_position`, `set_image_alt_text`, `set_image_wrap_distances`, `format_chart`, `set_chart_data`,
    `set_chart_position`, `resize_chart`, `delete_chart`, `group_drawings`, `ungroup_drawing`, `set_group_position`,
    `set_z_order`;
  - tables and layout: `format_table_cell`, `format_table_cell_text`, `set_table_dimensions`,
    `insert_page_break`, `remove_section_break`, `update_table_of_contents`;
  - document properties and forms: `set_core_properties`, `set_content_control_value`, `set_note_numbering`,
    `replace_text`.
- `xlsx_execute_task`: 87 -> 89 write intents (+ `replace_cell_text`, `replace_shape_text`). `xlsx_read` is unchanged
  (22).
- The full lists: [CAPABILITIES.md](CAPABILITIES.md), checked against the tool schemas by a test.

### Safety changes (refused by name, before any write)
- DOCX: a write on a protected document (`document-protected`, with the protection type).
- DOCX: `rewrite_paragraph` on a paragraph that holds a form field / content control. 1.2.0 could report success while
  deleting the field.
- DOCX: on a document with pending tracked changes, a write that would touch a pending change, or any write while
  track changes is on and the intent does not support it, is refused with a named reason. Writes on parts without a
  pending change work, and the existing revisions stay as they were.
- DOCX: `split_table_cell` above 7 columns in a table that is not fixed-layout is refused from the stored layout,
  without opening an editor.
- DOCX: an image selector that matches in more than one document part (body / header / footer) is refused as
  ambiguous; name the part.
- DOCX: setting "do not check spelling" (`noProof`) is refused by name: the editor engine cannot keep it. The read
  reports it from the saved file.

### Fixes (selection)
- DOCX `read_formatting` no longer fails as a whole when the saved file cannot be read; only the field read from it
  says so.
- DOCX: multi-paragraph footnotes and endnotes can be edited; editing a note keeps its reference.
- XLSX `copy_sheet` copies all eight conditional-format types; a rule on another sheet no longer blocks the copy.
- XLSX: an open that starts while the previous editor is still being stored no longer waits the full timeout.

### Document Server
- Cell (XLSX) Bridge: `euro-office-bridge-v1/9.3.5.0/29`, unchanged from 1.2.0.
- Word (DOCX) Bridge: new fresh-install plan `documentserver-patches/9.3.5.0/fresh-install-v2.0.0.json` -- cell `/29`
  (unchanged) + word `euro-office-bridge-word-v1/9.3.5.0/19`, built from the unpatched 9.3.5.0 bundles; its word output
  hash equals the bundle of the reference deployment. Word `/5` (the 1.2.0 plan) remains accepted: the new DOCX
  capabilities that need a later word revision are refused by name there, never guessed.

## 1.2.0

**Compatibility note:** no Document Server upgrade is required to keep existing capabilities working -- every
`/16`/`/17`-accepted read and write intent from 1.1.0 is unchanged. `read_tables`, `read_hyperlinks` and the
table-aware structural writes below need Document Server cell Bridge `euro-office-bridge-v1/9.3.5.0/18` or later;
on `/16`/`/17` they refuse with `CAPABILITY_MISSING`, never a guessed value.

- new tool `document_create`: see below -- exposed tools: 4 -> 6 (+ `product_status`, `document_create`)
- `xlsx_execute_task`: 62 -> 87 write intents; `docx_execute_task`: 38 -> 46 write intents
- the full list of accepted read operations and write intents: [CAPABILITIES.md](CAPABILITIES.md), checked against
  the tool schemas by a test
- XLSX, writes on a sheet that holds an Excel Table (read through `read_tables`, Document Server cell Bridge `/18`):
  `insert_rows` / `delete_rows` / `insert_columns` / `delete_columns` beside the table (the table entirely before the
  cut) now apply -- they used to be refused on any sheet with a table; one that would cut through or shift the table is
  refused before the write (`xlsx-structure-overlaps-table`). `merge_range` overlapping a table is refused
  (`xlsx-merge-overlaps-table`); `sort_range` of a range only partly over a table is refused (`xlsx-sort-overlaps-table`),
  a sort of exactly the table's range still sorts it. On a runtime without the table read, merge and sort behave as before.
- XLSX: new write intent `create_table` -- an Excel Table over a range whose first row is the header (public
  `FormatAsTable`: automatic name, the engine's default style). Refused before any write, each named: a range that
  overlaps a table or a pivot table, a merge inside the range, a single row, a blank / formula / duplicate header
  (case-insensitive). Verified through `read_tables`, which needs Document Server cell Bridge `/18`.
- DOCX `read_formatting`: a paragraph whose text also occurs elsewhere (or holds a tab) could report the properties
  of its text without its last characters -- on a paragraph holding a hyperlink, and on some multi-run paragraphs --
  so a mixed paragraph could read as uniformly bold. Its properties now come from a range verified to hold exactly
  the paragraph's text; when no such range is found the properties are reported unread, never guessed.
- DOCX: a paragraph with text around a hyperlink (one or more links) can now be formatted (`format_text`) and given a
  footnote or endnote (`add_footnote`, `add_endnote`) -- the link stays, the note reference goes at the paragraph's end.
  These used to end in `DISPATCHED_OUTCOME_UNKNOWN` without a write. `rewrite_paragraph` on a paragraph holding a
  hyperlink is now refused before any write (`FAILED`, `rewrite-target-holds-hyperlink`) instead of the same unknown
  outcome: a rewrite would delete the link.
- new tool `document_create`: a new, empty `docx`, `xlsx` or `pptx`, produced by DocBuilder from a structure-only seed
  and written to a local path or to a path in the requester's Nextcloud files. An existing file is never replaced; a
  Nextcloud target answers the new `fileId`, which the co-editing tools (`docx_execute_task`, `xlsx_execute_task`) take
  for every further edit.
- `xlsx_read` gains `read_tables` (every Excel Table of one sheet: name, range, header/totals rows, column names,
  style flags, autoFilter presence) and `read_hyperlinks` (every hyperlink of one sheet: target address, internal
  location, screen tip, kind) -- both require Euro-Office Document Server Bridge `euro-office-bridge-v1/9.3.5.0/18`;
  on the 1.1.0-accepted `/16` or `/17` Bridge both operations refuse with `CAPABILITY_MISSING`, never a guessed value.
- The XLSX Bridge-backed writes (alignment indent / shrink, print settings, column-width canonicalization, chart
  gap/overlap and series order, chart delete, series marker / line style) are accepted on the `/18` Bridge as well:
  every pre-existing `/17` Bridge handler is byte-identical on `/18`, so switching the Document Server from `/17` to
  `/18` keeps them working instead of refusing them.

## 1.1.0

**Upgrade note:** this release requires Euro-Office Document Server **9.3.5.0** with the cell (XLSX) Bridge
`euro-office-bridge-v1/9.3.5.0/17` and the word (DOCX) Bridge `euro-office-bridge-word-v1/9.3.5.0/5` (fresh install:
`documentserver-patches/9.3.5.0/fresh-install-v1.1.0.json`, see INSTALL.md). Document Server 9.3.4.60 and its Bridge revisions
are no longer accepted; against the cell `/16` Bridge every XLSX write is refused.

Upgrading from 1.0.x: 1.0.x accepts only Document Server 9.3.4.60 and 1.1.0 only 9.3.5.0, so there is no block set
both releases accept -- the compatibility-first order of UPDATE.md does not apply to this one step. Upgrade the
Document Server to 9.3.5.0 with the blocks above and switch the product to 1.1.0 in the same maintenance window;
between the two steps the editor operations are refused (fail-closed), no document is changed.

- new tool `docx_execute_task`: DOCX write tasks through the same executor, confirmed save and read-back verification
  as XLSX -- 38 write intents (paragraphs, lists, tables, text and table formatting, page setup, headers and footers,
  styles, numbering, footnotes and endnotes, links, bookmarks, comments, images)
- `xlsx_execute_task`: 6 -> 62 write intents (structure, sheets, ranges, formats, conditional formats, validation,
  filters, charts, shapes and images, defined names, print and page layout, pivots, array formulas, comments)
- `xlsx_read`: 3 -> 16 read operations; `docx_read`: 5 -> 12 read operations
- the full list of accepted read operations and write intents: [CAPABILITIES.md](CAPABILITIES.md), checked against the
  tool schemas by a test
- protected sheets: a write into a protected sheet is refused before dispatch, and a hidden formula is not returned
  by a read
- a drawing whose size reads 0 x 0 after a reopen is reported `UNOBSERVABLE`, not as a size
- the public tree carries the test helpers; a test whose subject is a private file (the live harnesses, internal
  documents) is skipped there with a named reason

## 1.0.1

- CI runs on Node.js 22 (the runtime the release is accepted on). On Node.js 20 the test script's glob
  (`node --test "test/**/*.test.cjs"`) is not expanded, so the 1.0.0 CI test job failed before running any test;
  the suite itself passes on Node.js 20 when the files are listed explicitly. No runtime or product change.

## 1.0.0

First public release.

- stdio MCP server with `product_status`, `xlsx_read`, `docx_read` and `xlsx_execute_task`
- requester-own access: every editor operation runs with the calling user's own Nextcloud credential through a
  loopback broker; no service account, no permission layer of its own
- reference broker (`reference-broker/`) implementing the broker contract
- Document Server 9.3.4.60 blocks: Bridge for XLSX (`euro-office-bridge-v1/9.3.4.60/8`) and DOCX
  (`euro-office-bridge-word-v1/9.3.4.60/3`), and a chart read layer (`euro-office-chart-read-v1/9.3.4.60/1`); fresh
  install from the unpatched bundles with pinned input and output hashes
- reproducible artifact build (two builds of one commit are byte-identical)
- fail-closed startup and operation: invalid config, missing broker, unknown Document Server runtime or an unserved
  capability are refused with a named reason
