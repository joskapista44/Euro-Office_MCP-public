# Euro-Office_MCP

An MCP server (stdio) that reads and edits XLSX and DOCX files stored in Nextcloud through a real Euro-Office
Document Server editor session -- as the requesting user, with that user's own Nextcloud permissions. It also renders
and inspects saved DOCX files and reference PDFs, read-only.

- **One execution framework, format-specific adapters.** Editor lifecycle, execution safety, persistence, retry,
  verification and metrics are shared; XLSX and DOCX semantics live in their own adapters.
- **Profiles (new in 2.0).** One server, four tool sets: `full` (default, every tool), `docx`, `xlsx` and `core`. A
  profile only decides which tools are exposed and which adapters are loaded; it never widens or narrows what a
  requester is allowed to do.
- **Agent skills (new in 2.0).** `skills/core`, `skills/docx` and `skills/xlsx` are short usage guides for an AI agent
  driving the server: load `core` plus the format you work on.
- **Nextcloud is the only access authority.** The server never holds a Nextcloud password. A loopback broker
  fetches the editor configuration with the requester's own Nextcloud app password; there is no service account
  and no permission layer of its own. A reference broker ships in [`reference-broker/`](reference-broker/README.md).
- **Fail-closed.** An invalid config, a missing broker or browser, an unknown Document Server runtime or an
  unproven capability refuses the operation -- or, for one field of a read, answers `UNOBSERVABLE:<reason>` -- instead
  of guessing.

## Tools

| tool | profiles | what it does |
|---|---|---|
| `product_status` | all | read-only status: identity, artifact, config schema, lifecycle gate, dependencies; returns no secrets |
| `xlsx_read` | `full`, `xlsx` | read-only XLSX read of a Nextcloud file as the calling requester |
| `xlsx_execute_task` | `full`, `xlsx` | an XLSX write task (`{ id?, steps }`), persisted with a confirmed save; allowlisted intents only |
| `docx_read` | `full`, `docx` | read-only DOCX read |
| `docx_execute_task` | `full`, `docx` | a DOCX write task, persisted with a confirmed save; allowlisted intents only |
| `document_create` | `full`, `docx`, `xlsx` | a new, empty document; in the `docx` / `xlsx` profile only that format |
| `docx_render_pdf` | `full`, `docx` | renders a saved DOCX to PDF, read-only |
| `docx_rendered_lines`, `docx_rendered_objects`, `docx_table_render_geometry` | `full`, `docx` | the rendered layout of a saved DOCX: lines, drawn objects, table geometry |
| `docx_reference_map`, `docx_effective_fonts`, `docx_editable_objects` | `full`, `docx` | structural inspection of a saved DOCX |
| `pdf_render_pages`, `pdf_page_geometry`, `pdf_compare_pages`, `pdf_graphics_inventory`, `pdf_table_geometry`, `pdf_chart_semantics` | `full`, `docx` | read-only inspection of a reference PDF (or of a saved DOCX rendered to PDF); a PDF is never edited |

Tools per profile: `core` 1, `xlsx` 4, `docx` 17, `full` 19. The exact input schema of each tool, including the
accepted operations and intents, is returned by `tools/list`; the accepted read operations and write intents of this
release are listed in [CAPABILITIES.md](CAPABILITIES.md).

The three usage skills (`skills/core`, `skills/docx`, `skills/xlsx`) are also served by the MCP itself: the `initialize`
result carries the skill text that fits the selected profile as `instructions` (clients cut it at 4096 characters), and
`resources/list` / `resources/read` return the whole `SKILL.md` of each skill of the profile as `euro-office://skills/<core|docx|xlsx>`.
The `skills/` folder stays for installing the skills by hand.

## Requirements

- Node.js 22 (the release is built, tested and accepted on 22; `package.json` `engines` keeps the floor at 20)
- Nextcloud with the Euro-Office integration app, reachable over HTTPS
- Euro-Office Document Server **9.3.5.0** with this project's Document Server blocks installed
  ([`documentserver-patches/`](documentserver-patches/), [INSTALL.md](INSTALL.md) §1): the cell (XLSX) Bridge
  `euro-office-bridge-v1/9.3.5.0/29` and the word (DOCX) Bridge `euro-office-bridge-word-v1/9.3.5.0/19`
  (`fresh-install-v2.0.0.json`). The word `/5` of 1.2.0 is still accepted, with the DOCX capabilities that need a later
  word revision refused by name. Any other Document Server build or Bridge revision is refused until revalidated.
- `playwright-core` 1.62.1 (bundled) and the `chromium-headless-shell` revision 1234 browser, at the path named in
  the config
- a broker on loopback, e.g. the reference broker, and one app password per requesting Nextcloud user
- upgrading from 1.0.x is a Document Server version change: 1.0.x accepts only Document Server 9.3.4.60 and 1.1.0 or
  later only 9.3.5.0, so the Document Server upgrade and the product switch need one maintenance window (see
  [CHANGELOG.md](CHANGELOG.md) and [UPDATE.md](UPDATE.md))

Upgrading from 1.x: [docs/MIGRATION-2.0.md](docs/MIGRATION-2.0.md). With the default profile, 2.0 is a drop-in
replacement: every 1.2.0 tool, read operation and write intent is still offered.

## Documentation

- [INSTALL.md](INSTALL.md) -- build, install, configure, profiles, agent skills, connect an MCP client
- [docs/MIGRATION-2.0.md](docs/MIGRATION-2.0.md) -- upgrading from 1.x
- [UPDATE.md](UPDATE.md) and [ROLLBACK.md](ROLLBACK.md)
- [SECURITY.md](SECURITY.md) -- trust model and how to report a vulnerability
- [CHANGELOG.md](CHANGELOG.md)
- [CAPABILITIES.md](CAPABILITIES.md) -- the tools per profile, the accepted read operations and write intents
- [`docs/M12-REFERENCE-BROKER-CONTRACT.md`](docs/M12-REFERENCE-BROKER-CONTRACT.md) -- the broker contract

## Licence

Apache License 2.0 -- see [LICENSE](LICENSE) and [NOTICE](NOTICE).
