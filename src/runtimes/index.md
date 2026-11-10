---
description: 'The Formulon runtimes at a glance: WebAssembly, Python, Native Node, and the CLI share one engine and differ in packaging, memory, and error handling.'
---

# Runtimes

Formulon ships one calculation core through several host surfaces. Choose by deployment constraints, not by formula semantics. If two runtimes disagree on a workbook, treat that as a bug or a documented compatibility gap.

::: info Same engine, different host contract
WASM, Python, Native Node, and CLI should share calculation behavior. What changes is packaging, file access, memory ownership, startup cost, and how errors cross the host boundary.
:::

| Runtime | Package | Use when |
| --- | --- | --- |
| [WASM](/runtimes/wasm) | `@libraz/formulon` on npm | Browser, worker, or Node deployment without native addon assumptions |
| [Python](/runtimes/python) | `formulon` on PyPI | Scripts, notebooks, data pipelines, and batch recalculation |
| [Native Node](/runtimes/node-native) | `@libraz/formulon-native`, built from a source checkout | Node services that can deploy a platform-specific `.node` addon |
| [CLI](/runtimes/cli) | `formulon` binary from GitHub Releases | Shell workflows, CI snapshots, and issue reproduction |

## Choosing between them

[Choose a surface](/start/choose-runtime) is the decision guide for these runtimes, MCP and the C ABI.

Exact signatures and per-binding differences are in the [API reference](/api/), starting with the [surface matrix](/api/surfaces).

## What is not decided here

Runtime choice does not prove Excel compatibility. Before using Formulon for business-critical workbooks, check [Compatibility](/compatibility/) and run fixtures against your own files.
