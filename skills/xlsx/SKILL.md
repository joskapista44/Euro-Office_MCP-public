---
name: euro-mcp-xlsx
description: Use EURO-MCP to read, create, edit, and verify Excel XLSX workbooks, including formulas, tables, charts, conditional formatting, and pivots.
---

# EURO-MCP XLSX usage

Load with the core skill for Excel workbook editing.

- Discover current `xlsx_read` operations and `xlsx_execute_task` intents from the live schema.
- Read workbook overview, exact sheet and range, formulas, formatting, merges, validations, conditional formatting, tables, charts, pivots, names and protection as relevant.
- Address worksheets by their actual identity/name and cells by exact A1 ranges; account for merges, formulas and dependent sheets.
- When writing formulas or copying sheets, preserve other sheets, formulas, formatting, chart and CF rules; do not treat a named refusal as a successful edit.
- Write formulas through `write_range.formulas` (each cell `=...`) or `write_array_formula`; a leading `=` inside `values` is refused.
- `verifyStoredContent` proves only `write_range` cells; other intents are listed as not proven. Confirm them with `xlsx_read`.
- `create_pivot`: the multi-field (v2) shape is confirmed end to end; the single row / column / `Sum of` shape and `refresh_pivot` may answer `DISPATCHED_OUTCOME_UNKNOWN` although the pivot is correct. Read the pivot back (`read_pivots`) before retrying.
- Confirm durable results after save and reopen, including unrelated-sheet preservation where applicable.
- Use existing public API or Bridge access to existing engine functions; never change the editor engine or persistence format.
- Keep the workbook editing plan in the agent, not inside a new MCP orchestration tool.
