---
description: Use @libraz/formulon-native, an N-API addon with the WASM Workbook API, built from source to avoid WASM heap copies in Node services.
---

# Native Node Integration

`@libraz/formulon-native` (`packages/npm-native` in the engine repository) is a Node.js [N-API](https://nodejs.org/api/n-api.html) addon with the same Workbook API as the WASM package. It runs as a native binary, so it has no WASM heap copies, no 32-bit address-space ceiling, and no cross-origin isolation requirement.

::: info Glossary: N-API
Node's stable C interface for native addons. An addon built against one N-API version loads on every later Node release that supports it, so one `.node` binary per OS and CPU serves several Node versions.
:::

## Build and first call

The addon is not published to npm. Build and stage it from a source checkout (a C++17 toolchain, CMake, and Node 22 or newer are required):

```sh
git clone https://github.com/libraz/formulon.git
cd formulon
git checkout v{{ DOCS_VERSION }}
make NODE_NATIVE_BUILD_DIR=build-node-native node-package
```

`node-package` builds `formulon.node` (the `node-native` step) and stages it with the JavaScript entry under `packages/npm-native/dist/`; `make node-test` does the same and then runs the addon's tests.

A checkout carries no prebuilt `.node` binary: the `prebuild` CI workflow stages one per OS and architecture as a workflow artifact only, and importing the package never fails: `createFormulon()` rejects with a plain `Error` that names the platform and the paths it looked in (not a `FormulonError`) when no native build matches. `FORMULON_NATIVE_ROOT` replaces the directory it looks in.

Import the staged entry by its path (`./packages/npm-native/dist/index.mjs`), or link the `packages/npm-native` directory into your project with `npm install /path/to/formulon/packages/npm-native`, which gives the package name used below.

```js run
import createFormulon from '@libraz/formulon-native'

const formulon = await createFormulon()
console.log(formulon.evaluateFormula('=SUM(1,2,3)')) // 6

const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setFormula('A1', '=1+2')
  console.log(ws.getValue('A1')) // 3
} finally {
  wb.dispose()
}
```

Reads return native values (`null`, number, boolean, string, `ExcelError`, or a 2-D array), and in the default `CalcMode.Auto` a read computes the cells a write left dirty, so no `recalc()` call sits between `setFormula` and `getValue`. `recalc()` stays as the explicit "compute now".

Call `dispose()` when the workbook leaves scope. JavaScript garbage collection also finalizes a handle the caller missed, but only as a best-effort fallback.

Choose Native Node when:

- your deployment can install a platform-specific `.node` binary,
- large workbooks make WASM heap copies or the 32-bit address space a constraint,
- you want the parallel scheduler without browser isolation constraints.

Choose WASM when you need a browser or cannot ship a native addon.

## API surface

Native Node has the same `Workbook` and `Sheet` methods and enums as the WASM package, documented in [WASM API](/api/wasm#main-workbook-methods), with the same arguments, return values, and `FormulonError` failures.

Like the WASM package, `createFormulon()` (the default and a named export) resolves to a frozen `Formulon` object. It holds `Workbook`, `FormulonError`, the value tables, `ErrorDisplayName`, and the module functions `evaluateFormula`, `getVersion`, `enumName`, `setLogMinLevel`, `setLogSink`, `mergeFunctionMetadata`, and the state-free helpers (`getFunctionMetadata`, `listFunctionNames`, `localizeFormula`, `canonicalizeFormula`, `getLocaleFacts`, `compareText`, `getImageInfo`, and the rest of the list in the [WASM API](/api/wasm#module)).

The staged `index.d.ts` is the authoritative declaration file.

| Difference | WASM | Native Node |
| --- | --- | --- |
| `createFormulon(options)` | Loads `formulon.wasm`; `locateFile`, `print`, and `printErr` apply | Resolves at once; the options are accepted and unused; rejects with a plain `Error` naming the platform when no prebuild matches |
| `getMemoryUsage()` | Returns the estimate | Returns the estimate and refreshes the external-memory figure reported to V8 |
| `recalcParallel()` workers | Only the `/threads` entry starts workers | The parallel scheduler is always available |
| Log sink delivery | Synchronous | A record raised on an engine thread reaches the sink after the native call returns |
| `FormulonError` identity | Class of `@libraz/formulon` | A separate class; test `e.name === 'FormulonError'` when both packages are loaded |

`getMemoryUsage()` estimates the bytes held by cells, shared strings, passthrough parts, and workbook metadata; it is not an allocation ledger. On Native Node each call also refreshes the external-memory figure reported to V8, so the garbage collector sees large native workbooks; the figure is a hint and goes stale between the points where the addon updates it. After `dispose()` it throws `BindingInvalidHandle`, like every member but `disposed`.

## Read next

- [Surface matrix](/api/surfaces) — what each binding currently exposes.
- [Sheets, cells and structure](/workbook/operations) — what the shared workbook API can do.
