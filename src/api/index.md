---
description: 'Setup guides and API reference for each Formulon runtime (WASM, Native Node, Python, CLI, C), plus the shared conventions, symbol index and upgrade notes.'
---

# Runtimes and API reference

Formulon ships one calculation core through several host surfaces. Choose by deployment constraints, not by formula semantics. If two runtimes disagree on a workbook, treat that as a bug or a documented compatibility gap.

::: info Same engine, different host contract
WASM, Python, Native Node, and CLI should share calculation behavior. What changes is packaging, file access, memory ownership, startup cost, and how errors cross the host boundary.
:::

## Runtime map {#runtime-map}

| Runtime | Package | Use when | Guide | Reference |
| --- | --- | --- | --- | --- |
| WASM | `@libraz/formulon` on npm | Browser, worker, or Node deployment without native addon assumptions | [WASM guide](/runtimes/wasm) | [WASM API](/api/wasm): `@libraz/formulon` module, native values, `FormulonError`, `Workbook` and `Sheet` methods |
| Native Node | `@libraz/formulon-native`, built from a source checkout | Node services that can deploy a platform-specific `.node` addon | [Native Node guide](/runtimes/node-native) | None separate; the addon declares the same `Workbook` surface as WASM (source-built N-API addon, workbook methods, explicit disposal), see [Package surfaces](/api/surfaces) |
| Python | `formulon` on PyPI | Scripts, notebooks, data pipelines, and batch recalculation | [Python guide](/runtimes/python) | [Python API](/api/python): `formulon`, `Workbook`, `Sheet`, native values, `FormulonError` |
| CLI | `formulon` binary from GitHub Releases | Shell workflows, CI snapshots, and issue reproduction | [CLI guide](/runtimes/cli) | [CLI reference](/api/cli): `eval`, `recalc`, `dump`, `paginate`, `profiles`, and command semantics |
| C | Stable C11 ABI, built from source (`formulon_static` or shared `formulon`) | Custom language bindings and native hosts | None | [C API](/api/c): stable C11 ABI, record versioning, pointer lifetimes, and custom bindings |

## Shared pages {#shared-pages}

| Page | Scope |
| --- | --- |
| [Package surfaces](/api/surfaces) | Runtime maturity and packaging differences |
| [API conventions](/api/conventions) | Native values, errors, A1 strings, and partial updates across surfaces |
| [Symbol index](/api/index-symbols) | Every symbol across the WASM, Python, and C surfaces, with the page that documents it |
| [Upgrading](/api/upgrading) | Changes to watch for when moving between versions |

## Choosing between them {#choosing}

[Choose a surface](/start/choose-runtime) is the decision guide for these runtimes, MCP and the C ABI.

Exact signatures and per-binding differences are in the reference pages above, starting with [Package surfaces](/api/surfaces). For conceptual behavior, read [Workbook Engine](/workbook/) and [Compatibility](/compatibility/) first.

## What is not decided here {#not-decided-here}

Runtime choice does not prove Excel compatibility. Before using Formulon for business-critical workbooks, check [Compatibility](/compatibility/) and run fixtures against your own files.
