---
name: euro-mcp-docx
description: Use EURO-MCP to read, create, edit, and verify Word DOCX documents, including tables, styles, drawings, tracked changes, and PDF reference comparison.
---

# EURO-MCP DOCX usage

Load with the core skill for Word editing or DOCX reproduction from a read-only reference.

- Discover current `docx_read` operations and `docx_execute_task` intents from the live tool schema; the installed build is authoritative.
- Read text, runs/formatting, tables, page setup, styles, numbering, images, shapes, charts, comments, notes, content controls and tracked changes as needed. Do not assume an `ACCEPTED` read covers every nested property.
- Identify the exact paragraph/table cell/drawing/part/section before writing. Prefer an explicit, unambiguous target; runtime-only drawing IDs may not survive a new session.
- For changes involving fields, section breaks, track changes or protected content, inspect the actual stored state and respect measured engine limits.
- For visual work use `docx_render_pdf`, rendered geometry and PDF comparison tools where available; PDF is a read-only reference/output, not a PDF Editor target.
- Check saved OOXML or fresh-reopen evidence when the tool receipt says persistence is not fully observable.
- `verifyStoredContent` proves only `rewrite_paragraph` steps; for every other DOCX step it answers `UNCERTAIN` (`read-incomplete`). Confirm those with a fresh `docx_read`.
- Give a `rewrite_paragraph` that may be retried a structural anchor (`after` / `before` / `kind` / `headingPath`). A text-only selector whose old text is gone is refused on retry, not answered `SATISFIED`.
- Do not flatten an editable document to page images to claim success.
- No Document Server engine changes; Bridge may call **existing** internal functionality only.
