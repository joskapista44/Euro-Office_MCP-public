---
name: euro-mcp-core
description: EURO-MCP connection, profile selection, authentication boundaries, atomic tool usage, and saved-document verification. Use when connecting to or operating EURO-MCP.
---

# EURO-MCP core usage

Use this skill when an agent needs to select EURO-MCP capabilities. Load the DOCX or XLSX skill only when the task needs that format.

- Choose the `docx` profile for Word/DOCX editing and read-only PDF references; `xlsx` for Excel; `full` only for mixed-format work. Profiles affect **tool visibility**, not authorization.
- Call `product_status` to inspect runtime identity when necessary.
- Work with the calling user's own Nextcloud permissions and broker credentials. Never supply another user's identity.
- Read the relevant object and its current properties before editing; target the intended object explicitly.
- Use `*_execute_task` for supported atomic intents; do not infer undocumented parameters. The live `tools/list` input schema is authoritative.
- Verify saved/reopened state and preservation of unrelated content when the task requires a durable change. A successful dispatch is not by itself persistence proof.
- To get stored-content proof, set `task.verifyStoredContent: true` (adds ~11-13 s). Read the receipt's `persistence.state` (`FORCESAVE_CONFIRMED`, `UNCERTAIN_MAY_PERSIST`, `FAILED`, `EDITOR_CLEAN`, `NOT_REQUIRED`) and `persistence.storedContent.status` (`VERIFIED`, `UNCERTAIN`, `MISMATCH`, `NOT_APPLICABLE`). Only `VERIFIED` is stored-content proof; `UNCERTAIN` is never success.
- A dispatched write cannot be cancelled. A client timeout, cancel or disconnect lets it run to completion, and a resend in the same server process is refused `BUSY`. After any timeout, or a `FAILED` / `EDITOR_CLEAN` save, READ the document before resending: the change may already be stored, and the retry then answers `SATISFIED`.
- Distinguish `APPLIED`, `SATISFIED`, named refusal, `UNOBSERVABLE`, and uncertain outcomes; never claim a refused action succeeded.
- The MCP executes capabilities; the agent chooses the plan and acceptance criteria. Do not automate a document-reconstruction planner inside MCP.
- No sdkjs/Document Server engine, serializer, converter or history/revision modifications.
