---
description: Install Formulon for JavaScript and WebAssembly, Python, or the CLI, or build it from source, with the Node and Python version requirements.
---

# Install

Use the surface that matches where the workbook will run.

::: warning Production installs
The README commands try Formulon out. For a production service, commit the lockfile, install the exact version it records, and upgrade deliberately: read the [CHANGELOG](https://github.com/libraz/formulon/blob/main/CHANGELOG.md) and the [upgrading guide](/guides/upgrading) first, then run your own workbooks through the new version before it ships. Formulon is pre-1.0, so a minor release can change the API.
:::

The package commands below install the version these pages describe. To build the same release yourself, follow [Build from source](/development/build-from-source). The cell packages have their own release cycle; [Language switching](/cell/language-switching) covers their runtime locale and calculation-profile controls.

## JavaScript / WebAssembly

::: code-group

```sh [npm]
npm install --save-exact @libraz/formulon@{{ DOCS_VERSION }}
```

```sh [yarn]
yarn add --exact @libraz/formulon@{{ DOCS_VERSION }}
```

```sh [pnpm]
pnpm add --save-exact @libraz/formulon@{{ DOCS_VERSION }}
```

:::

Use this for browsers, workers, and Node-based services that should run the WASM build. The package is ESM-only and requires Node 22 or newer when used in Node. TypeScript users need TypeScript 5.7 or newer: the type declarations use `Uint8Array<ArrayBuffer>` and reference the `esnext.disposable` lib, which older compilers do not have. The native addon's declarations have the same floor.

The default WASM entry and the standard `formulon-cell` loader run serially without cross-origin isolation. The parallel build at `@libraz/formulon/threads` needs a cross-origin isolated page; see [Cross-origin isolation](/runtimes/wasm#cross-origin-isolation) for the headers.

### Supported runtimes

| Environment | Status |
|---|---|
| Node.js | 22 or newer, for the WASM package and the native addon |
| Browsers | The current major versions of Chrome, Edge, Firefox and Safari |
| `@libraz/formulon/threads` | Needs a cross-origin isolated page; without one, use the default entry |
| Deno, Bun | Not verified; no result is claimed either way |

## Python

```sh
python -m pip install formulon=={{ DOCS_VERSION }}
```

Use this for scripts, notebooks, and batch jobs. The wheel requires Python 3.10 or later and ships a standalone Formulon C-ABI WASM module plus a pure-Python wrapper driven through `wasmtime`; it does not require NumPy, Cython, or pybind11 at runtime.

## CLI

Use the standalone binary for `eval`, `recalc`, and workbook inspection from a shell or CI. [GitHub Releases](https://github.com/libraz/formulon/releases) carries one archive per platform (`darwin-arm64`, `linux-x64`, `linux-arm64`), each with a `.sha256` checksum file:

```sh
curl -LO https://github.com/libraz/formulon/releases/download/v{{ DOCS_VERSION }}/formulon-{{ DOCS_VERSION }}-linux-x64.tar.gz
tar -xzf formulon-{{ DOCS_VERSION }}-linux-x64.tar.gz
export PATH="$PWD/formulon-{{ DOCS_VERSION }}-linux-x64:$PATH"

formulon --version
formulon eval '=SUM(1,2,3)'
formulon recalc input.xlsx -o output.xlsx
```

`formulon --version` prints `formulon <version>`, which is the quickest check that the binary on `PATH` is the one you installed. `eval`, `recalc`, `dump`, and `paginate` accept `--profile` to select the Excel profile and `--now` to fix the evaluation clock.

## formulon-cell

::: code-group

```sh [npm]
npm install --save-exact @libraz/formulon-cell@0.14.0 @libraz/formulon-cell-vue@0.14.0
```

```sh [yarn]
yarn add --exact @libraz/formulon-cell@0.14.0 @libraz/formulon-cell-vue@0.14.0
```

```sh [pnpm]
pnpm add --save-exact @libraz/formulon-cell@0.14.0 @libraz/formulon-cell-vue@0.14.0
```

:::

`@libraz/formulon-cell` is the framework-independent core. Add `@libraz/formulon-cell-vue` or `@libraz/formulon-cell-react` for the matching adapter; see [formulon-cell install](/cell/install).

## From source

Check out the tag these docs describe and build:

```sh
git clone https://github.com/libraz/formulon.git
cd formulon
git checkout v{{ DOCS_VERSION }}
make build
make test
```

`make build` produces a debug CLI at `build/bin/formulon_cli`. The WASM, Python and Native Node bindings have their own build targets; see [Build from source](/development/build-from-source), and [Native Node integration](/runtimes/node-native) for staging the `.node` addon.
