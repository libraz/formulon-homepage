---
description: 'Find out which Excel function names Formulon recognizes, which run locally, and which are stubs for cloud services such as COPILOT or WEBSERVICE.'
---

# Formula Coverage

This page explains which Excel function names Formulon recognizes and which of them execute locally. Internally, it reflects the runtime registry report from `RegistryCatalog.CoverageReport` and the availability annotations in `tools/catalog/function_status.tsv`.

<CellFeatureDemo feature="lookup-functions" />

::: warning Recognized does not mean locally executable
The {{ FUNCTION_COUNT }}-function number is the count of Excel function names Formulon recognizes. It includes names that Excel routes to external services or host-specific state, such as `COPILOT`, `PY`, `IMAGE`, `RTD`, `STOCKHISTORY`, `WEBSERVICE`, translation functions, and CUBE connection functions. Those are recognized deliberately, but they are not local implementations.
:::

## Summary

Formulon recognizes **{{ FUNCTION_COUNT }}** Excel function names: **{{ FUNCTION_IMPLEMENTED }} real implementations, including {{ FUNCTION_ENV_BOUND }} environment-bound (`CELL`, `INFO`), plus {{ FUNCTION_STUBS }} unavailable stubs**.

| Status | Count | Meaning |
| --- | ---: | --- |
| Real implementation | {{ FUNCTION_IMPLEMENTED }} | Evaluated locally; {{ FUNCTION_ENV_BOUND }} (`CELL`, `INFO`) depend on workbook or host state |
| Unavailable service stub | {{ FUNCTION_STUBS }} | Recognized by name and arity, but returns a deterministic Excel error because the required external service is outside Formulon |
| **Total recognized** | **{{ FUNCTION_COUNT }}** | |

<DiagramLayers
  label="Of the {{ FUNCTION_COUNT }} recognized function names, {{ FUNCTION_IMPLEMENTED }} are implemented locally and {{ FUNCTION_STUBS }} are stubs for external services that return a deterministic Excel error."
  caption="Recognizing a function name does not mean Formulon runs it locally: {{ FUNCTION_STUBS }} names need an external service."
  :layers="[
  { title: '{{ FUNCTION_COUNT }} recognized function names', nodes: [
    { label: '{{ FUNCTION_IMPLEMENTED }} local implementations', note: 'Includes CELL, INFO (host state)' },
    { label: '{{ FUNCTION_STUBS }} unavailable stubs', note: 'Return a deterministic Excel error', tone: 'alt' }
  ] }
]" />

Formulon evaluates almost every recognized function locally, but it does not embed Microsoft 365 cloud services, a Python cloud runtime, an HTTP client, an OLAP cube connection, an RTD COM provider, or Copilot.

The panel below reads the same registry at runtime: `formulon.listFunctionNames()` for the index and `formulon.getFunctionMetadata(name)` for canonical name, arity, and availability class. Its counts come from the engine, not from this page. Its try-it field evaluates a call, so you can see what a recognized-but-unavailable name returns. Function metadata is locale-invariant and carries no human-readable signatures or descriptions; a host can merge its own localized help catalog on top.

<FunctionLookupDemo />

## Recognized Functions By Category

| Category | Recognized | Notes |
| --- | ---: | --- |
| Math & Trig | 82 | Local implementation |
| Statistical | 149 | Local implementation |
| Logical | 20 | Local implementation |
| Text | 54 | Local implementation |
| Date & Time | 25 | Local implementation |
| Lookup & Reference | 39 | Local implementation, including dynamic-array lookup behavior; `IMAGE` and `RTD` are unavailable service stubs |
| Financial | 56 | Includes `STOCKHISTORY` as an unavailable service stub |
| Engineering | 54 | Local implementation |
| Information | 19 | Includes environment-bound `CELL` and `INFO`; no unavailable service stubs in this category |
| Database | 12 | Local implementation |
| Web | 4 | `ENCODEURL` and `FILTERXML` are implemented; `WEBSERVICE` and `PY` are unavailable service stubs |
| Cube | 7 | Recognized as unavailable service stubs; live OLAP connections are outside Formulon |
| 2024 / 2025 additions | 6 | Includes unavailable service stubs such as `COPILOT`, `TRANSLATE`, and `DETECTLANGUAGE` |

## Function names and localized formula text

The registry uses canonical English names. `getFunctionMetadata(name)` remains the same under every profile, while `localizeFunctionName(name, profileId)` and `localizeFormula(formula, profileId)` produce the spelling a user sees in a selected Excel profile. These are `Workbook` methods in JavaScript; Python exposes them as the module functions `formulon.get_function_metadata`, `formulon.localize_function_name`, and `formulon.localize_formula`. The inverse methods (`canonicalizeFunctionName`, `canonicalizeFormula`) return canonical names and invariant stored formula text. This separation lets an editor switch language without changing the workbook's stored formula representation. See [Workbook language](/workbook/language) for the conversion boundary and [Cell language switching](/cell/language-switching) for the interactive editor flow.

Do not pass a locale argument to `getFunctionMetadata`; localization is an explicit profile-aware operation. The current profile catalog is in [Locale profiles](/compatibility/locale-profiles).

`FILTERXML` evaluates locally on Windows profiles, but returns `#NAME?` on `mac-*` profiles because Mac Excel does not provide it. `WEBSERVICE` is also an unknown name on Mac. A name in the catalog does not imply availability on every host.

## Unavailable service stubs

These names are intentionally recognized so workbooks fail in a predictable, Excel-shaped way instead of producing `#NAME?` from an unknown parser path. They are outside Formulon's local calculation boundary.

| Function(s) | Why it is not locally implemented | Formulon behavior |
| --- | --- | --- |
| `COPILOT` | Requires the Microsoft 365 Copilot / LLM service | Fixed `#NAME?` |
| `PY` | Requires Microsoft 365's hosted Python runtime | Fixed `#NAME?` |
| `IMAGE` | Requires image fetching and rendering host support | Fixed `#VALUE!` |
| `RTD` | Requires an external Real-Time-Data provider | Fixed `#N/A` |
| `STOCKHISTORY` | Requires Microsoft market-data service / network I/O | Fixed `#VALUE!` |
| `WEBSERVICE` | Requires HTTP/network I/O | Windows: `#VALUE!`; Mac: `#NAME?` |
| `TRANSLATE`, `DETECTLANGUAGE` | Require cloud translation / language services | Fixed `#NAME?` |
| `CUBEKPIMEMBER`, `CUBEMEMBER`, `CUBEMEMBERPROPERTY`, `CUBERANKEDMEMBER`, `CUBESET`, `CUBESETCOUNT`, `CUBEVALUE` | Require a live OLAP cube connection | Fixed `#N/A` |

## Practical guidance

For an existing workbook, treat formula coverage as the first gate, not the final proof. Create a small fixture for every business-critical formula family and compare results against your target Excel profile.

Use the CLI to inspect a workbook:

```sh
formulon dump --view formulas workbook.xlsx > formulas.txt
```

For the current oracle checks and their report commands, see [Verification tracks](/compatibility/oracle-testing#verification-tracks).

## Source of truth

The recognized-name list lives in `tools/catalog/functions.txt`. Availability annotations live in `tools/catalog/function_status.tsv`; omitted entries default to real local implementations. The runtime registry test verifies that recognized names resolve at runtime, while the status file prevents that recognition count from being mistaken for a local implementation count.
