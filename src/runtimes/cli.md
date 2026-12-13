---
description: The formulon command evaluates formulas, recalculates .xlsx files, dumps workbook contents, and paginates print areas from a shell or CI job.
---

# CLI Workflows

The `formulon` command runs the engine from shell scripts, CI jobs, and issue reproductions, with no host-language integration to write.

## Install and first run

```sh
curl -LO https://github.com/libraz/formulon/releases/download/v{{ DOCS_VERSION }}/formulon-{{ DOCS_VERSION }}-linux-x64.tar.gz
tar -xzf formulon-{{ DOCS_VERSION }}-linux-x64.tar.gz
./formulon-{{ DOCS_VERSION }}-linux-x64/formulon eval '=SUM(1,2,3)'   # 6
```

Archives exist for `linux-x64`, `linux-arm64`, and `darwin-arm64`, each with a `.sha256` file beside it. Move the `formulon` binary onto your `PATH` to use the commands below as written.

::: info Glossary: standalone binary
One executable with the engine and its libraries linked in. It needs no Node, Python, or Formulon shared library; only the operating system's C and C++ runtime libraries.
:::

The five commands:

- `eval`: evaluate one formula on a fresh, empty workbook, or at A1 of a sheet of an existing one (`--in`).
- `recalc`: recalculate every formula of a workbook and write the result to a new file.
- `dump`: print formulas, values, sheet names, or metadata in a diff-friendly form.
- `paginate`: resolve one worksheet's print area and page breaks.
- `profiles`: list the supported Excel profile ids, one per line.

`eval`, `recalc`, `dump`, and `paginate` accept `--profile ID` (default `win-365-en_US`) and `--now DATE`, which pins `NOW()`, `TODAY()`, and relative date filters for the invocation. Neither is saved into the file. Pass both in CI so results do not depend on the runner's locale or clock. `--profile` selects the Excel profile whose semantics apply; formula text passed to `eval` stays en-US (comma separators, English function names) unless `--local` says it is spelled in the profile's locale.

`eval` separates three outcomes. A well-formed formula that names something unknown, such as `=SUMM(1)`, is a cell-level result: it prints `#NAME?` and exits `0`. A formula that does not parse exits `65` and prints `formulon: eval: <message> at <line>:<column>` on stderr, so a script can reject syntax errors by exit code alone. A call with no formula exits `64`. The remaining codes are `1` (engine failure, including an empty or corrupt input workbook), `66` (input file missing or unreadable), `73` (output file cannot be created) and `74` (I/O error). [CLI reference](/api/cli) lists every flag, output format, and exit code.

## Examples

```sh
formulon --version                          # formulon <version>
formulon eval --json '=1/0'                 # {"format":1,"rows":[[{"kind":"error","value":"#DIV/0!"}]]}
echo '=SUM(1,2)' | formulon eval -          # 3
formulon eval --in input.xlsx --sheet Sheet1 '=SUM(A1:C1)'   # evaluated at A1; the workbook is not saved
formulon recalc --profile win-365-en_US --now 2026-10-09T09:30:00 input.xlsx -o output.xlsx
formulon recalc --threads 4 input.xlsx -o output.xlsx
formulon dump --view formulas input.xlsx
formulon dump --view values output.xlsx
formulon dump --view values --sheet Sheet1 --range A1:B2 output.xlsx
formulon dump --view sheets input.xlsx
formulon dump --view metadata input.xlsx
formulon paginate --sheet Sheet1 input.xlsx   # a sheet name or a 0-based index
formulon profiles
formulon recalc - -o - < input.xlsx > output.xlsx   # stdin to stdout
formulon recalc --json input.xlsx -o output.xlsx    # {"format":1,"status":"ok","output":...,"bytes":N,"warnings":[...]}
```

`dump` selects what it prints with `--view formulas|values|sheets|metadata` (default `formulas`). `recalc`, `dump`, `paginate`, and `profiles` also accept `--json`, which prints one JSON object that starts with `{"format":1,`; `recalc --json` reports the outcome and the loss warnings in that object and is refused (exit `64`) together with `-o -`. An input path of `-` reads the workbook from stdin, and `recalc -o -` writes the `.xlsx` to stdout (refused when stdout is a terminal).

::: tip --view values recalculates; --view formulas does not
`dump --view values` recalculates the workbook before printing values, so it sees up-to-date results. `dump --view formulas` and `dump --view metadata` skip recalculation to stay cheap and side-effect-free: `dump` and `paginate` open the file with calculation set to manual and show values as stored. `--sheet` and `--range` limit `--view formulas` and `--view values` to one sheet or A1 range. `eval --in` is the opposite case: it calculates in Auto mode, so the result reflects the workbook's current inputs.
:::

## End option parsing with `--`

Every command accepts `--` to end option parsing. Put command options before it, then pass exactly one positional formula (`eval`) or input path (`recalc`, `dump`, `paginate`). This also permits a relative path beginning with `-`:

```sh
formulon dump --view sheets -- -input.xlsx
formulon recalc --quiet -o output.xlsx -- -input.xlsx
```

## Output format follows the -o extension

`recalc` picks the saved container format from `-o`'s extension, not from the input file: `.xlsx` writes OOXML and `.xlsb` writes MS-XLSB. Any other extension needs `--format xlsx|xlsb` and otherwise exits `64`; `--format` must agree with a `.xlsx` or `.xlsb` extension. `-o -` writes `.xlsx` to stdout unless `--format` says otherwise.

```sh
formulon recalc model.xlsx -o model.xlsb
formulon recalc model.xlsx -o model.out --format xlsx
```

Writing XLSB can drop or defer features that XLSX keeps; `recalc` reports each loss on stderr (see [Loss warnings](/api/cli#loss-warnings)), and [File format support](/compatibility/file-format-support) lists the boundaries. The write is atomic, so a failed load, recalc, or save leaves an existing target unchanged.

A malformed formula stored in the input file stays loadable and becomes a `#NAME?` cell after recalculation; it does not fail the command.

`recalc` is serial unless `--threads N` is given (`0` for automatic detection, `1` for the caller thread only, `2..8` for a worker cap).

## Iterative calculation

Workbooks with intentional circular references need iterative calculation. Without it, the cells of a cycle and the formulas that read them keep the values stored in the file, by the rules in [Circular references with iteration off](/workbook/calculation-settings#iteration-off), and `recalc` still exits `0`:

```sh
formulon recalc circular.xlsx -o circular.xlsx --iterative
```

`--iterative` enables iterative calculation and preserves the workbook's maximum-iteration and convergence-threshold settings. The CLI has no flags to override those two workbook settings; configure them in the workbook before invoking `recalc`.

An iterating cycle continues from the values the file holds, so running `recalc --iterative` on its own output advances the cycle further, as recalculating the open workbook again does in Excel.

## CI usage

`dump --view values` and `dump --view formulas` write stable text that a checked-in golden file can be diffed against. [CI workbook regression](/scenarios/ci-regression) covers the snapshot setup and how to handle volatile and external-service functions.

## Read next

- [CLI reference](/api/cli) — full command syntax.
- [CI workbook regression](/scenarios/ci-regression) — snapshots, a GitHub Actions job, and the review policy.
- [CI workbook regression scenario](/scenarios/ci-regression) — example pipeline.
