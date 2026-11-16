---
description: Filesystem permissions, session isolation, the reachable low-level API, and mutation failure behavior.
---

# Security model

`formulon-mcp` runs as a local stdio process with the filesystem permissions granted by its host. It has no built-in directory allowlist, authentication layer, or per-user session access control. Apply filesystem and process restrictions in the MCP client or operating system when required.

## Paths and writes

Workbook input paths, workbook output paths, and preview artifact paths resolve in the server process. Relative paths use its working directory, which may differ from the directory visible in a chat. Use absolute paths when configuring an agent workflow.

Changing the working directory does not restrict filesystem access. The server can read, create, or overwrite any accessible path accepted by its tools. Besides workbook opens and saves, four tool inputs touch the filesystem: `formulon_preview_range` writes `.png` or `.svg` files through `outputPath`, `formulon_image_operation` reads a local image through `path` on `insert` and `insertInCell` and writes extracted picture bytes through `outputPath` on `get` and `getInCell`, and `formulon_theme_operation` reads a `.thmx` file on `apply` and writes one on `save` through `path`.

A workbook save writes to a temporary file beside the destination and then renames it, so a failed save does not truncate an existing file at that path.

<DiagramFlow
  label="formulon_save_session resolves its destination from the explicit outputPath, then the session's previous output path, then the original source path. It writes a temporary file beside the destination and renames it onto the destination."
  caption="Each source applies only when the one before it is absent; a new workbook with none of them is refused."
  :steps="[
  { label: 'Explicit outputPath', note: 'Used when given' },
  { label: 'Previous output path', note: 'Used when the session has saved before' },
  { label: 'Original source path', note: 'Overwrites the input workbook', tone: 'alt' },
  { label: 'Temporary file', note: 'Written beside the destination' },
  { label: 'Rename', note: 'Replaces the destination' }
]" />

Omitting `outputPath` can overwrite the input workbook. Use a separate explicit output path for review workflows. Saving returns a byte count and diagnostics, not downloadable workbook bytes.

## Session lifetime and isolation

Each `sessionId` identifies a separate in-memory workbook. Separate server processes have separate session tables. Within one process, callers that know a session ID can use it; IDs are handles rather than access credentials.

Closing a workbook discards its in-memory state, including unsaved changes. Server termination discards all sessions. There is no automatic persistence or recovery journal. The MCP client manages the child process; ensure it stops the server when the connection is closed.

## Validated inputs and partial mutations

Tool schemas validate JSON shapes before dispatch. Higher-level operations also resolve addresses and enforce their own limits. Cell batches preflight addresses and finite numbers; layout batches preflight their complete operation list before applying it.

Validation is not a transaction. An engine failure during application can leave earlier writes in place. A low-level mutating call marks the session dirty before invoking the engine, even if the call fails. Inspect the workbook after a failed mutation; reopen the source in a new session to discard partial work. A failure is reported as `<StatusName>: <message> (<context>)` with a JSON item `{code, message, context}`. See [workflow](/mcp/workflow#responses-and-errors).

## Reachable API

`formulon_workbook_call` invokes only methods that `formulon_workbook_api` lists, which the server reads from the installed engine's declarations, on the handle kinds the engine declares. It does not evaluate JavaScript or execute caller-supplied code. Raw save methods, workbook lifecycle methods, callback-taking methods, and methods that take or return raw bytes, maps, or iterators are withheld; [What is allowlisted](/mcp/advanced#what-is-allowlisted) lists them and names the high-level tool to use instead. A raw save would also bypass session bookkeeping, so every workbook write goes through `formulon_save_session` or `formulon_update_workbook`.

The set of reachable methods is bounded; it does not establish whether a requested edit is appropriate.

## Calculation, previews, and external content

The server does not run VBA. Existing macro and drawing content may be preserved as passthrough parts where the engine supports it; inspect load and save diagnostics for the actual file. The engine does not fetch external workbook links automatically.

Formula calculation uses the Formulon WASM engine. PNG previews use the packaged native `@resvg/resvg-js` renderer and installed system fonts. The server exposes no HTTP transport or arbitrary module-loading tool. Package installation through `npx` can require network access; calculation itself uses the local engine.

For format and formula limits, read [file format support](/compatibility/file-format-support) and [formula coverage](/compatibility/formula-coverage). For rendering limits, read [layout and previews](/mcp/layout-preview).
