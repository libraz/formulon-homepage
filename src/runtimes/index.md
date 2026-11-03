---
description: 'Compare the Formulon runtimes: WebAssembly, Python, Native Node, and the CLI share one engine and differ in packaging, memory, and error handling.'
---

# Runtimes

Formulon ships one calculation core through several host surfaces. Choose by deployment constraints, not by formula semantics. If two runtimes disagree on a workbook, treat that as a bug or a documented compatibility gap.

::: info Same engine, different host contract
WASM, Python, Native Node, and CLI should share calculation behavior. What changes is packaging, file access, memory ownership, startup cost, and how errors cross the host boundary.
:::

| Runtime | Use when |
| --- | --- |
| [WASM](/runtimes/wasm) | Browser, worker, or Node deployment without native addon assumptions |
| [Python](/runtimes/python) | Scripts, notebooks, data pipelines, and batch recalculation |
| [Native Node](/runtimes/node-native) | Node services that can deploy a platform-specific `.node` addon |
| [CLI](/runtimes/cli) | Shell workflows, CI snapshots, and issue reproduction |

## Choosing between them

The step-by-step decision, including MCP and the C ABI, is in [Choose a surface](/start/choose-runtime).

- Use WASM when workbook data starts in the browser, when upload privacy matters, or when a server should not receive the raw file.
- Use Python when the workbook is part of report generation, scheduled jobs, data validation, or notebook workflows.
- Use Native Node only when a service can ship native artifacts and large workbooks make WASM heap copies or the 32-bit memory ceiling a problem.
- Use CLI for reproducible issue reports, CI snapshots, and one-off recalculation checks.

Exact signatures and per-binding differences are in the [API reference](/api/), starting with the [surface matrix](/api/surfaces).

## What is not decided here

Runtime choice does not prove Excel compatibility. Before using Formulon for business-critical workbooks, check [Compatibility](/compatibility/) and run fixtures against your own files.
