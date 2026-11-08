---
description: 'Entry point to the Formulon API reference: pick the C API, WASM API, Native Node, Python API, or CLI page, plus the surface matrix comparing them.'
---

# API Reference

Use this section when you know which runtime you are integrating and need exact surface details.

| Page | Scope |
| --- | --- |
| [Surface matrix](/api/surfaces) | Runtime maturity and packaging differences |
| [C API](/api/c) | Stable C11 ABI, record versioning, pointer lifetimes, and custom bindings |
| [WASM API](/api/wasm) | `@libraz/formulon` module, native values, `FormulonError`, `Workbook` and `Sheet` methods |
| [Native Node](/runtimes/node-native) | Source-built N-API addon, workbook methods, and explicit disposal |
| [Python API](/api/python) | `formulon`, `Workbook`, `Sheet`, native values, `FormulonError` |
| [CLI reference](/api/cli) | `eval`, `recalc`, `dump`, `paginate`, `profiles`, and command semantics |
| [Symbol index](/api/index-symbols) | Every symbol across the WASM, Python, and C surfaces, with the page that documents it |

Cross-surface conventions (native values, errors, A1 strings, partial updates) are on [API conventions](/guides/api-conventions). For conceptual behavior, read [Workbook Engine](/workbook/) and [Compatibility](/compatibility/) first.
