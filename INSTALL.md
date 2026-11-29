# Install

Paths below are the defaults (`/opt/euro-office-mcp`, `/etc/euro-office-mcp/config.json`); any other path works if
it is named consistently.

## 1. Document Server blocks

The server only works against an Euro-Office Document Server **9.3.5.0** carrying this project's blocks. They are
inserted into the editor bundles by `documentserver-patches/9.3.4.60/install_bridge.py` -- the same patcher script,
pointed at the `documentserver-patches/9.3.5.0/fresh-install-v2.0.0.json` plan via `--plan` (the script is SHA256-based and
plan-parameterized, so it did not need its own 9.3.5.0 copy) -- driven by that plan, which pins the exact UNPATCHED
input bundle hash, each block hash and the exact output hash. Any other input (a different build, an already
modified bundle) is refused and nothing is written.

The plan installs the cell (XLSX) Bridge `euro-office-bridge-v1/9.3.5.0/29` and the word (DOCX) Bridge
`euro-office-bridge-word-v1/9.3.5.0/19`; its output hashes are the bundles of the reference deployment. The
`fresh-install-v1.2.0.json` plan (cell `/29` + word `/5`) is still accepted: on its word `/5` output every DOCX capability
that needs a later word revision is refused by name, never guessed. `fresh-install.json` (`/16` + `/3`) and
`fresh-install-v1.1.0.json` (`/17` + `/5`) are earlier plans, kept for the record only.

Locate the bundles the editor actually loads (historically
`<documentserver>/sdkjs/cell/sdk-all.js` and `<documentserver>/sdkjs/word/sdk-all.js`), keep a copy of each, then:

```sh
cd documentserver-patches/9.3.4.60
python3 install_bridge.py --plan ../9.3.5.0/fresh-install-v2.0.0.json --target cell --input <cell sdk-all.js> --check
python3 install_bridge.py --plan ../9.3.5.0/fresh-install-v2.0.0.json --target cell --input <cell sdk-all.js> --apply --output /tmp/cell-sdk-all.js
python3 install_bridge.py --plan ../9.3.5.0/fresh-install-v2.0.0.json --target word --input <word sdk-all.js> --check
python3 install_bridge.py --plan ../9.3.5.0/fresh-install-v2.0.0.json --target word --input <word sdk-all.js> --apply --output /tmp/word-sdk-all.js
```

`--check` prints `STATUS=PATCHABLE` (or `ALREADY_PATCHED`, exit 0, nothing to do); `--apply` verifies the output hash
before writing. Move each verified output over the served bundle atomically, keeping owner, group and mode.

The server checks the Bridge identity (`documentServerVersion` + `patchVersion`) on every Bridge call, not at
startup: against a Document Server without the expected blocks the affected fields read `UNOBSERVABLE:<reason>` and
Bridge writes are refused -- there is no fallback. `product_status` does not probe the Document Server (it reports
`ds.status = FAIL_CLOSED`, `reason = LIVE_PROBE_NOT_WIRED`); verify the blocks with a read instead (§7).

## 2. Build the artifact

From a committed revision of this repository (a dirty tree is refused):

```sh
node scripts/build-artifact.cjs --rc <commit> --out ./dist
sha256sum -c ./dist/euro-office-mcp-<ARTIFACT_VERSION>.tgz.sha256
```

Two builds of the same commit are byte-identical. The artifact contains the runtime (`bin/`, `src/`, `config/`, the
package files) and its production dependencies (`playwright-core` 1.62.1), installed from the lockfile.

## 3. Install the artifact

```sh
V=<ARTIFACT_VERSION>
sudo mkdir -p /opt/euro-office-mcp/releases
sudo tar -xzf ./dist/euro-office-mcp-$V.tgz -C /opt/euro-office-mcp/releases
sudo mv /opt/euro-office-mcp/releases/euro-office-mcp-$V /opt/euro-office-mcp/releases/$V
sudo cp ./dist/euro-office-mcp-$V.manifest.json /opt/euro-office-mcp/releases/$V/artifact.json
sudo ln -sfn releases/$V /opt/euro-office-mcp/current
```

`artifact.json` carries the tarball's own hash (a tarball cannot contain it); without it the identity reports
`ARTIFACT_SHA256=NOT_RECORDED`.

## 4. Browser

The pinned headless browser (`chromium-headless-shell` revision 1234) goes into the directory the config names as
`playwright.path`:

```sh
sudo env PLAYWRIGHT_BROWSERS_PATH=/opt/euro-office-mcp/playwright \
  node /opt/euro-office-mcp/current/node_modules/playwright-core/cli.js install --only-shell chromium
```

The server never downloads a browser itself; a missing or different revision is refused.

## 5. Broker

The server needs a broker on loopback that turns the requester's bearer token into that user's own Nextcloud
access. Use the [reference broker](reference-broker/README.md) or an implementation of
[the contract](docs/M12-REFERENCE-BROKER-CONTRACT.md). Each requesting user needs:

- a bearer token, stored in a file readable only by the user that runs the MCP server
  (`EURO_OFFICE_MCP_TOKEN_PATH`, default `~/.agent-token`);
- a Nextcloud app password of their own, known only to the broker.

## 6. Configure

Copy `config/euro-office-mcp.example.json` to `/etc/euro-office-mcp/config.json` and set the Nextcloud URL, the
Document Server URL, the broker route and `playwright.path`. The config never holds a secret: secret-shaped keys are
refused at startup. Validate it:

```sh
/opt/euro-office-mcp/current/bin/euro-office-mcp.cjs --check-config      # CONFIG_OK <identity>, else exit 78
/opt/euro-office-mcp/current/bin/euro-office-mcp.cjs --identity          # product / artifact / runtime identity
```

The config path is `--config <path>`, else `$EURO_OFFICE_MCP_CONFIG`, else `/etc/euro-office-mcp/config.json`.

## 7. Connect an MCP client

The server speaks MCP over stdio: no daemon, no port. Register it as a stdio server, for example:

```json
{
  "mcpServers": {
    "euro-office": {
      "command": "node",
      "args": ["/opt/euro-office-mcp/current/bin/euro-office-mcp.cjs"],
      "env": { "EURO_OFFICE_MCP_TOKEN_PATH": "/home/<user>/.euro-office-mcp-token" }
    }
  }
}
```

Smoke test:

- `initialize` returns `instructions` (the usage skills of the selected profile) and `resources/list` returns the
  `euro-office://skills/...` resources of that profile; this needs no extra installation, the skill files are part of the artifact;
- `tools/list` returns 19 tools with the default profile (see [README.md](README.md#tools)); with `--profile xlsx` 4,
  `--profile docx` 17, `--profile core` 1;
- `product_status` reports the released identity (`artifact.version`, `artifact.sha256`, `released: true`);
- `xlsx_read` with `operation: "read_range"` and `format: true` on a small range of a workbook you can open returns
  `ok: true` and no `UNOBSERVABLE:` value -- that exercises the broker, the browser and the cell (XLSX) blocks. For
  DOCX, check a `docx_read` result the same way.

## 8. Profiles

`--profile full|docx|xlsx|core` selects the tool set one server process exposes; without `--profile` the server runs
`full`, the tool set of every earlier release plus the 2.0 additions. An unknown profile is refused at startup.

| profile | tools | for |
|---|---|---|
| `full` (default) | all 19 | mixed Word and Excel work |
| `docx` | `product_status`, `docx_read`, `docx_execute_task`, `document_create` (DOCX only), the DOCX render / inspection tools and the read-only PDF tools (17) | Word work and PDF reference comparison |
| `xlsx` | `product_status`, `xlsx_read`, `xlsx_execute_task`, `document_create` (XLSX only) (4) | Excel work |
| `core` | `product_status` (1) | identity and health checks |

A profile changes **tool visibility and which adapters load**, not authorization: every call still runs as the
requester, with that user's own Nextcloud permissions, and the credential / requester / route fields are refused in
every profile alike. To offer several profiles to one client, register one stdio entry per profile with the same
requester token file:

```json
{
  "mcpServers": {
    "euro-office-docx": { "command": "node", "args": ["/opt/euro-office-mcp/current/bin/euro-office-mcp.cjs", "--profile", "docx"] },
    "euro-office-xlsx": { "command": "node", "args": ["/opt/euro-office-mcp/current/bin/euro-office-mcp.cjs", "--profile", "xlsx"] }
  }
}
```

A running server keeps the profile it started with; switch by starting the other entry.

## 9. Agent skills

The release ships three agent skills (YAML front matter `name` / `description`):

| file | skill | load it for |
|---|---|---|
| `skills/core/SKILL.md` | `euro-mcp-core` | every agent that uses the server: profiles, identity, outcomes, verification |
| `skills/docx/SKILL.md` | `euro-mcp-docx` | Word / DOCX work, together with `core` |
| `skills/xlsx/SKILL.md` | `euro-mcp-xlsx` | Excel / XLSX work, together with `core` |

MCP `tools/list` does not install or load skills; skill installation is a client-side step. Give each agent the
skills of the profile it uses -- `core` plus `docx` and/or `xlsx` -- and nothing more, so no agent carries guidance for
tools it cannot see. For a client that reads skills from `~/.claude/skills/<name>/SKILL.md`:

```sh
R=/opt/euro-office-mcp/current
for s in core docx xlsx; do                     # e.g. only "core docx" for a docx-profile agent
  mkdir -p ~/.claude/skills/euro-mcp-$s
  cp "$R/skills/$s/SKILL.md" ~/.claude/skills/euro-mcp-$s/SKILL.md
done
```

Copy exactly these three directories: the bundled `node_modules/` also contain `SKILL.md` files of a dependency
(`playwright-core`) that are not part of this product. The live `tools/list` schema stays authoritative over any
skill text.
