---
description: 'Workflow patterns for Formulon: browser upload, Node service, Python batch job, CI regression check, AI agent editing, and an embedded spreadsheet UI.'
---

# Applications {#scenarios}

These pages show how Formulon fits into concrete workflows. Each scenario uses a different runtime or product — pick the one closest to your deployment, then read the matching page under [Runtimes and API](/api/) for setup details.

::: info Start with a real workbook
After the one-formula quick start, test one representative workbook as early as possible. Spreadsheet engines fail or succeed on workbook details, not only on isolated formulas.
:::

<DiagramLayers
  :layers="[
    { title: 'Where the workbook arrives', nodes: [
      { label: 'Browser upload', note: 'WASM, file stays on the device' },
      { label: 'Upload API / service', note: 'Native Node or WASM' },
      { label: 'Scheduled job / notebook', note: 'Python' },
      { label: 'Pull request', note: 'CLI snapshots in CI' },
      { label: 'AI agent', note: 'formulon-mcp tools', tone: 'alt' },
      { label: 'Spreadsheet UI in a web app', note: 'formulon-cell (beta)', tone: 'alt' }
    ] },
    { title: 'Shared engine', nodes: [{ label: 'One C++17 core', note: 'load → mutate → read → save' }] }
  ]"
  label="Six ways a workbook reaches Formulon: browser upload on WASM, an upload API or service on Native Node or WASM, a scheduled job or notebook on Python, a pull request through CLI snapshots, an AI agent through formulon-mcp, and a spreadsheet UI through formulon-cell. All six run the same C++17 core."
  caption="Each scenario differs in where the bytes come from and go; the calculation is the same core."
/>

| Scenario | Runtime | Goal |
| --- | --- | --- |
| [Browser workbook upload](/scenarios/browser-upload) | WASM | Recalculate a user-uploaded `.xlsx` without sending it to a server |
| [Node service recalculation](/scenarios/node-service) | Native Node / WASM | Recalculate uploaded or internally generated workbooks behind an API |
| [Python batch recalculation](/scenarios/python-batch) | Python | Recalculate reports or models in jobs and notebooks |
| [openpyxl returns None](/scenarios/openpyxl-formula-values) | Python | Fill in the formula values openpyxl reads as `None` |
| [CI workbook regression](/scenarios/ci-regression) | CLI | Detect formula and value drift in automated checks |
| [Agent workbook editing](/mcp/) | MCP | Let AI agents open, edit, recalculate, and save `.xlsx` or `.xlsb` through `formulon-mcp` |
| [Spreadsheet UI in a web app](/cell/) | formulon-cell (WASM) | Show and edit a workbook inside your own page; beta, evaluate before shipping to end users |

## What the scenarios share

Every scenario follows the same `load → mutate → read → save` lifecycle described in [Workbook lifecycle](/workbook/lifecycle). A read or a save recalculates dirty cells first. What changes between them is:

- where the bytes come from (`File`, file system, IO stream, MCP tool input),
- where the bytes go (`save()` result, written file, returned `bytes` field),
- which runtime owns memory and IO,
- how errors cross the host boundary.

## Compatibility gate

Before adopting any scenario, inspect the workbook's formulas and decide how to handle external-service functions. Formulon has **{{ FUNCTION_IMPLEMENTED }} real implementations among {{ FUNCTION_COUNT }} recognized names**, including the environment-bound `CELL` and `INFO`; the remaining {{ FUNCTION_STUBS }} are deliberate unavailable service stubs that return a fixed Excel error, such as `COPILOT`, `PY`, `IMAGE`, `WEBSERVICE`, `STOCKHISTORY`, `RTD`, and CUBE connection functions. Treat those as product decisions: reject the workbook, show a compatibility warning, or route it to an Excel-backed workflow.

For runtime-specific setup, see [Runtimes and API](/api/). For the engine-side flow, see [Workbook lifecycle](/workbook/lifecycle).
