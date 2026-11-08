---
description: Recalculate uploaded or generated .xlsx workbooks in a Node service behind an API, and choose between the Native Node addon and WebAssembly.
---

# Node Service Recalculation

Use this pattern when a server-side Node service accepts an uploaded or internally generated workbook, recalculates it, and returns either values, diagnostics, or a saved workbook. Choose Native Node when deployment can build or stage a platform binary from the source tree; choose WASM when portability matters more than native throughput.

::: tip Pick the runtime by deployment
Native Node avoids copying workbook bytes into the WASM heap, but it needs a `.node` binary built from `packages/npm-native` for each target platform. WASM deploys the same way on every Node environment. Formula results should match; a difference is a bug or a documented compatibility gap.
:::

## Flow

<DiagramFlow
  :steps="[
    { label: 'HTTP upload / internal job', note: 'Uploaded or generated workbook' },
    { label: 'Validate', note: 'Byte-size policy before loading' },
    { label: 'Load bytes', note: 'Cell-count policy after loading' },
    { label: 'Set inputs and profile', note: 'Profile such as win-365-en_US' },
    { label: 'Recalculate', note: 'Reads do it in Auto mode; recalc() computes now' },
    { label: 'Read checks and values', note: 'Values and diagnostics' },
    { label: 'Respond', note: 'JSON, or a saved workbook' }
  ]"
  label="Node service flow: accept an upload or internal job, validate the file, load the bytes, set inputs and profile, recalculate, read checks and values, then return JSON or a saved workbook"
  caption="The service boundary enforces size and cell-count limits and pins the profile, so a recalculation is reproducible."
/>

## Runtime choice

| Constraint | Prefer |
| --- | --- |
| Large workbooks, high request volume, controlled deployment | Native Node |
| Serverless or portable Node deployment | WASM |
| Same code path as browser upload | WASM |
| Avoid building/staging a platform-specific native binary today | WASM |

<DiagramLayers
  :layers="[
    {
      title: 'Can this deployment build or stage a .node binary today?',
      nodes: [
        { label: '@libraz/formulon-native', note: 'Yes. Built from source per platform' },
        { label: '@libraz/formulon', note: 'No. Same on every Node environment' }
      ]
    }
  ]"
  label="Decision: if the deployment can build or stage a platform-specific native binary today, choose Native Node for operational throughput; otherwise choose WASM for portability"
  caption="Choose Native Node only when the deployment can supply the binary; formula results should match either way."
/>

Native Node and WASM expose the same `Workbook` and `Sheet` methods, the same `FormulonError` failures, and the same value semantics. The [Surface matrix](/api/surfaces) lists where the JavaScript bindings and Python differ. The [Native Node integration](/runtimes/node-native) page shows error handling and explicit disposal for the service path.

## A complete HTTP handler

The handler below uses only `node:http`. It takes the uploaded `.xlsx` as the request body, sets an input, adds a formula, and answers with the recalculated value as JSON. The workbook is disposed in `finally` on every path.

```js run:node-server
import { createServer } from 'node:http'
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const MAX_BYTES = 10 * 1024 * 1024

async function readBody(req) {
  const chunks = []
  let size = 0
  for await (const chunk of req) {
    size += chunk.length
    if (size > MAX_BYTES) throw new RangeError('upload too large')
    chunks.push(chunk)
  }
  return Buffer.concat(chunks)
}

function reply(res, status, body) {
  res.writeHead(status, { 'content-type': 'application/json' })
  res.end(JSON.stringify(body))
}

const server = createServer(async (req, res) => {
  try {
    const bytes = await readBody(req)
    const wb = formulon.Workbook.load(bytes)
    try {
      const ws = wb.sheet(0)
      ws.setValue('A1', 100)
      ws.setValue('D1', '=SUM(A1:C1)')
      // Compute now, so a recalculation failure surfaces here and not in the response.
      wb.recalc()
      reply(res, 200, { total: ws.getValue('D1') })
    } finally {
      wb.dispose()
    }
  } catch (e) {
    if (e instanceof formulon.FormulonError) reply(res, 422, { error: e.message })
    else if (e instanceof RangeError) reply(res, 413, { error: e.message })
    else reply(res, 500, { error: 'internal error' })
  }
})

server.listen(Number(process.env.PORT))

// {"total":240}
```

In the default `CalcMode.Auto`, `getValue` and `save()` compute pending cells first, so the `recalc()` call is optional there. It stays useful as the verb for "compute now": to catch a recalculation failure at a known point, or after switching to `CalcMode.Manual` to batch edits. A cell error is a value, not an exception: `JSON.stringify` of an `ExcelError` gives `{"code":1}`, so send `String(value)` (`'#DIV/0!'`) when the client needs the Excel text. To return the recalculated workbook instead, respond with `wb.save()`, which is a `Uint8Array`.

A formula that does not parse throws `FormulonError` from `setValue` with the position in `e.parseError`; map it to a 4xx response. Text that comes from a user and must not become a formula goes through `ws.setText(cell, text)`.

## Service boundary

At the API boundary, make the conditions for reproducible recalculation explicit:

- reject files that exceed the byte-size policy before loading, then enforce the cell-count policy after loading;
- pin the engine version and Excel profile, for example `win-365-en_US` (the default);
- control volatile inputs such as the clock and random values when reproducible output is required;
- separate host failures from cell-level Excel errors;
- keep the original bytes until `save()` succeeds;
- decide how to handle unavailable service functions before accepting production traffic.

## Compatibility gate

Not every Microsoft 365 function can execute inside a Node service. Formulon has **{{ FUNCTION_IMPLEMENTED }} real implementations among {{ FUNCTION_COUNT }}** recognized names, including state-dependent `CELL` and `INFO`. Functions that need external services or live connections, including `COPILOT`, `PY`, `IMAGE`, `WEBSERVICE`, `STOCKHISTORY`, `RTD`, and CUBE functions, are recognized but return deterministic unavailable errors.

For user-uploaded workbooks, surface this as a workbook compatibility issue. For internal templates, fail CI when those functions appear in the formula snapshot unless an explicit exception exists.

## Operational checks

- Put recalculation behind request timeouts and queue limits.
- Log the Formulon version, profile, workbook fingerprint, and failure class.
- Snapshot representative templates in CI before upgrading Formulon.
- Compare important templates against Excel-derived fixtures when patch releases mention formula or file-format behavior changes.

## Read next

- [Native Node integration](/runtimes/node-native) — native service deployment.
- [WASM integration](/runtimes/wasm) — portable Node and browser-compatible deployment.
- [Formula coverage](/compatibility/formula-coverage) — {{ FUNCTION_IMPLEMENTED }} / {{ FUNCTION_COUNT }} real implementations and unavailable stubs.
- [CI workbook regression](/scenarios/ci-regression) — catching upgrade drift before deploy.
