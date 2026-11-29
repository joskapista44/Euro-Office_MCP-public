# Migrating from 1.x to 2.0

**Short version:** keep your MCP client entry as it is (no `--profile` = `full`), install 2.0.0 next to 1.x, switch,
restart the clients. Nothing in the config, the broker or the token handling changes. Then decide whether you want
profiles and agent skills.

## 1. What stays the same

| area | 1.2.0 | 2.0.0 |
|---|---|---|
| default tool set | 6 tools | the same 6 plus 13 new read-only tools (`full` = default) |
| tool inputs | -- | every 1.2.0 input is still accepted: each 1.2.0 input schema was checked against 2.0.0 and only widened |
| read operations / write intents | XLSX 22 / 87, DOCX 12 / 46 | every one still offered; XLSX 22 / 89, DOCX 18 / 93 |
| config | `schemaVersion` 2 | unchanged (`schemaVersion` 2); the same `--config` / `$EURO_OFFICE_MCP_CONFIG` resolution |
| broker contract, token file | -- | unchanged (`EURO_OFFICE_MCP_TOKEN_PATH`) |
| authorization | the requester's own Nextcloud permissions | unchanged, in every profile |
| Node.js, browser | Node 22 (floor 20), `playwright-core` 1.62.1, `chromium-headless-shell` 1234 | unchanged |
| Document Server | 9.3.5.0, cell Bridge `/29`, word Bridge `/5` | the same minimum still accepted; the 2.0.0 plan installs word `/19`, which unlocks the new DOCX capabilities (§4) |

## 2. What can behave differently

These writes are now **refused by name before any change** where 1.2.0 tried them. A client that retries on failure
should read the refusal reason instead of retrying:

- a DOCX write on a **protected document** (`document-protected`);
- `rewrite_paragraph` on a paragraph that holds a **form field / content control** (1.2.0 could delete the field
  while reporting success);
- a DOCX write that would touch a **pending tracked change**, or a write while track changes is on and the intent
  does not support it -- writes elsewhere in such a document now work and keep the existing revisions;
- `split_table_cell` above 7 columns in a table that is not fixed-layout;
- an **image selector that matches in more than one part** (body / header / footer): name the part;
- setting **"do not check spelling"** (`noProof`) on text.

New tools are read-only. A client that lists tools to show a menu will see 19 instead of 6 with the default profile.
Use a profile (§3) if you want the old, smaller list for one format.

## 3. Profiles (optional)

Add `--profile docx`, `--profile xlsx` or `--profile core` to an MCP entry to expose only that tool set
([INSTALL.md](../INSTALL.md) §8):
- an `xlsx`-profile process never loads DOCX code, and a `docx`-profile process never loads XLSX code;
- a profile never changes what a requester may do.

Two entries (`--profile docx` and `--profile xlsx`) can share one token file.

## 4. Document Server

No Document Server change is required to upgrade. With the cell `/29` + word `/5` blocks of 1.2.0, everything 1.2.0
did still works. The DOCX capabilities that need a later word Bridge revision are refused by name, never guessed.

To enable them, install the word `/19` block with the 2.0.0 plan, **before or together with** the product switch
(`fresh-install-v2.0.0.json`, [INSTALL.md](../INSTALL.md) §1; the cell block stays `/29`):
- the plan starts from the unpatched 9.3.5.0 word bundle;
- on an already `/5`-patched bundle it refuses: restore the unpatched copy you kept, then apply.

The order is compatibility-first, as for every update ([UPDATE.md](../UPDATE.md)).

**Rollback caveat:** 1.2.0 accepts only the word `/5` Bridge. If you install a later word revision for 2.0, put the
word `/5` bundle back **before** you switch the product back to 1.2.0 ([ROLLBACK.md](../ROLLBACK.md)).

## 5. Agent skills (optional, recommended for AI agents)

Install `skills/core` plus `skills/docx` and/or `skills/xlsx` into the agent's skill directory, matching the
profile it uses ([INSTALL.md](../INSTALL.md) §9). The skills carry no code. The live `tools/list` stays authoritative.

## 6. Checklist

1. Read [CHANGELOG.md](../CHANGELOG.md) 2.0.0.
2. Build or download the 2.0.0 artifact; verify its `.sha256`.
3. Install next to 1.x ([INSTALL.md](../INSTALL.md) §3). Run `--check-config` and `--identity` in place.
4. Switch `current`; restart the MCP clients (a running server keeps its release).
5. Smoke:
   - `tools/list` = 19 tools with the default profile;
   - `product_status` shows `artifact.version` `2.0.0-<commit>` and `released: true`;
   - one read per format.
6. Optional: profiles, skills, a later word Bridge revision.
