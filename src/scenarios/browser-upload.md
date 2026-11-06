---
description: 'Recalculate a user-uploaded .xlsx in the browser with WebAssembly so the file never reaches a server: load, edit inputs, recalc, and save.'
---

# Browser Workbook Upload

Use this pattern when a user uploads an `.xlsx`, your app recalculates it locally, and the browser returns values or a modified workbook — without ever sending the file to a server.

::: warning Browser hosting requirement
The default `@libraz/formulon` WASM entry is single-threaded and does not require cross-origin isolation. The optional `@libraz/formulon/threads` entry needs the COOP / COEP headers — see [Bundler setup](/cell/bundler) and [Troubleshooting](/start/troubleshooting).
:::

::: info Glossary: ArrayBuffer / Uint8Array
The browser represents file bytes with an `ArrayBuffer`, which a `Uint8Array` can read. Wrap the result of `File.arrayBuffer()` in `new Uint8Array(buffer)` before passing it to `Workbook.load()`. Keep that buffer available until loading finishes; transferring it to another worker detaches it from the sender.
:::

## Flow

<DiagramFlow
  :steps="[
    { label: 'User selects .xlsx', note: 'The file stays in the browser' },
    { label: 'Read ArrayBuffer', note: 'file.arrayBuffer() into a Uint8Array' },
    { label: 'formulon.Workbook.load', note: 'Throws FormulonError for a bad file' },
    { label: 'Mutate inputs', note: 'Write the input cells' },
    { label: 'wb.recalc()', note: 'Throws FormulonError on failure' },
    { label: 'Read or save', note: 'Cell values, or bytes from wb.save()' }
  ]"
  label="Browser upload flow: the user selects an .xlsx, the page reads its ArrayBuffer, loads it, mutates inputs, recalculates, then reads values or saves bytes"
  caption="The file is recalculated in the browser, so nothing is uploaded to a server."
/>

## Minimal implementation

```ts
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()

export async function recalcUpload(file: File) {
  const bytes = new Uint8Array(await file.arrayBuffer())
  const wb = formulon.Workbook.load(bytes)

  try {
    wb.recalc()
    const cell = wb.sheet(0).getValue(0, 0)
    return { cell, bytes: wb.save() }
  } finally {
    wb.dispose()
  }
}
```

The `try / finally` is the important shape — `wb.dispose()` releases WASM heap memory even when the helper or application throws during recalculation. A file that is not a workbook makes `Workbook.load()` throw `FormulonError` before there is anything to release.

The panel below is that function with a file picker and a live sheet attached. Choosing a workbook reads it with `File.arrayBuffer()`, hands the bytes to `Workbook.load()`, renders the recalculated result in an embedded `formulon-cell` grid, and offers the saved bytes as a download. A file that is not a workbook stops at `Workbook.load()` and shows the error message, the first row of the [error table](#error-surfaces) below.

<RecalcDemo />

## Running the engine off the main thread

Large workbooks can stall UI rendering during recalc. Move the engine into a dedicated worker:

```ts
// worker.ts
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()

self.onmessage = (event) => {
  try {
    const wb = formulon.Workbook.load(new Uint8Array(event.data))
    try {
      wb.recalc()
      const saved = wb.save()
      self.postMessage({ ok: true, bytes: saved }, [saved.buffer])
    } finally {
      wb.dispose()
    }
  } catch (e) {
    self.postMessage({ ok: false, message: (e as Error).message })
  }
}
```

```ts
// main.ts
const worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' })
worker.onmessage = (event) => updateUi(event.data)

const buffer = await file.arrayBuffer()
worker.postMessage(buffer, [buffer])
```

Listing a buffer in the transfer list moves it to the receiver instead of copying it; the sender's buffer is detached and cannot be used afterward. Read the buffer once and pass the same reference as both the payload and the transfer list. A second `file.arrayBuffer()` call creates a different buffer, and whichever one is not in the transfer list is copied.

<DiagramFlow
  :steps="[
    { label: 'Read ArrayBuffer', note: 'Main thread, read once' },
    { label: 'Transfer to worker', note: 'postMessage(buffer, [buffer])' },
    { label: 'Recalculate', note: 'The worker owns the buffer now', tone: 'alt' },
    { label: 'Transfer back', note: 'postMessage(bytes, [bytes.buffer])', tone: 'alt' },
    { label: 'Result ready', note: 'Main thread owns the output bytes' }
  ]"
  label="Main thread reads the ArrayBuffer, transfers ownership to the worker via postMessage with a transfer list, the worker recalculates and transfers the result buffer back, and the main thread regains ownership of the output bytes"
  caption="A transferred buffer is moved, not copied, so the sender cannot use it afterward."
/>

## Error surfaces

| Failure | Where it shows up | How to handle |
| --- | --- | --- |
| File is not a valid `.xlsx` | `Workbook.load()` throws `FormulonError` (`e.code`, `e.message`) | Show "this file is not a supported Excel workbook" |
| Cell-level Excel error | `cell.kind === ValueKind.Error` | Render `formulon.getErrorDisplayName(cell.errorCode)`; the upload itself succeeded |
| Save failed | `wb.save()` throws `FormulonError` | Surface the message; keep the original bytes available |
| Stub engine active (only when using `formulon-cell`'s `WorkbookHandle` with `preferStub: true`) | `isUsingStub()` returns true | Warn the user that calculations are disabled |

## UX checklist

- Validate file type and size client-side before loading.
- Show unsupported-function failures as workbook compatibility issues, not as upload failures.
- Keep the original `File` / `ArrayBuffer` until the recalculated output is stored somewhere durable, so a failed save does not lose the upload.
- Run the calculation in a worker if the UI must stay responsive.
- If you import `@libraz/formulon/threads`, serve COOP / COEP headers and handle a browser without `SharedArrayBuffer`.

## Fit check

This scenario works best when all data can remain local and users value privacy or offline behavior. If the workbook is very large or calculation must be centralized, evaluate Native Node or Python server-side paths instead.

## Read next

- [WASM Integration](/runtimes/wasm) — hosting and bundler requirements.
- [Workbook lifecycle](/workbook/lifecycle) — the engine flow behind this scenario.
- [formulon-cell](/cell/) — spreadsheet UI kit built on the same engine.
