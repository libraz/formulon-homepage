---
description: 'Pick the Formulon package for your host: WebAssembly in the browser, Native Node, Python, the CLI, MCP for AI agents, or the C ABI.'
---

# Choose a Surface

Formulon packages the same C++ core for several hosts. Each package is a *surface*: the API and distribution format one host sees.

::: info Same engine, different host contracts
The surface decides packaging, memory lifetime, deployment, and how host errors are reported. Formula results come from the shared core; where exact agreement matters, check it with the same engine version, profile and workbook on each surface you ship.
:::

| Surface | Best for | Package |
| --- | --- | --- |
| WebAssembly | Browser apps, workers, Node services | `@libraz/formulon` |
| Native Node | Node services that can build or stage a `.node` addon | `@libraz/formulon-native` (built from a source checkout, not on npm) |
| Python | Notebooks, batch jobs, data pipelines | `formulon` (Python 3.10 or later) |
| CLI | Shell scripts, CI checks, workbook inspection | GitHub Releases (`formulon --version` reports the build) |
| MCP | AI agents that open, edit and save workbooks | `@libraz/formulon-mcp` |
| C ABI | Host applications and custom bindings | repository build |

Pick the highest-level surface that fits your deployment. Drop to the C ABI only when you need a binding that is not already packaged.

JavaScript (WASM and Native Node) and Python share one API: the same calls, snake_case in Python, with reads returning native values. The surfaces differ in what surrounds it:

- **WASM** runs serially by default; `@libraz/formulon/threads` adds parallel recalculation on a cross-origin isolated page.
- **Python** runs one WASM instance per process. Calls are serialized and memory is not returned while the process lives, so use `multiprocessing` for parallel work, with each process holding its own workbooks.
- **CLI** evaluates a formula (`eval`, optionally against a file with `--in`), recalculates a file (`recalc`), and prints snapshots (`dump`, `paginate`). It cannot edit a cell; a syntax error in `eval` exits 65.

## Decision guide

<DiagramLayers
  :layers="[
    {
      title: 'Where does it run?',
      nodes: [
        { label: 'Browser', note: 'WASM, @libraz/formulon' },
        { label: 'Server / job', note: 'Choose by language, below' },
        { label: 'Shell / CI', note: 'CLI, from GitHub Releases' },
        { label: 'Agent / LLM', note: 'MCP, @libraz/formulon-mcp' }
      ]
    },
    {
      title: 'Server / job: which language?',
      nodes: [
        { label: 'Python', note: 'Python package: formulon' },
        { label: 'Node', note: 'Native Node or WASM, below' },
        { label: 'Other', note: 'C ABI, built from the repository' }
      ]
    },
    {
      title: 'Node: can you build or stage a .node addon?',
      nodes: [
        { label: '@libraz/formulon-native', note: 'Yes. Not on npm; built from source' },
        { label: '@libraz/formulon', note: 'No. WASM, no native build step' }
      ]
    }
  ]"
  label="Decision guide: browsers use WASM, shells and CI use the CLI, agents use MCP; server jobs choose by language, and Node chooses Native Node or WASM depending on whether a native addon can be built"
  caption="A Node service uses Native Node only when a .node addon can be built or staged; otherwise WASM covers it."
/>

| Requirement | Recommended surface |
| --- | --- |
| Browser upload, local preview, worker-side recalculation | WASM |
| A server must not receive the raw file, for upload privacy | WASM |
| Node service with no native install assumptions | WASM |
| Node service that can deploy native artifacts, where large workbooks make WASM heap copies or the 32-bit memory ceiling a problem | Native Node |
| Batch job, notebook, report generation, scheduled job or data validation | Python |
| CI workbook snapshots, reproducible issue reports, one-off recalculation checks | CLI |
| AI agent editing workbooks | MCP |
| New language binding | C ABI |
