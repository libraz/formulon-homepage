---
description: 'Reference for the formulon command-line tool: the eval, recalc, dump, paginate, and profiles commands, their options, exit codes, and loss warnings.'
---

# CLI Reference

The `formulon` binary ships as `formulon-<version>-<os>-<arch>.tar.gz` on GitHub Releases for darwin-arm64, linux-x64, and linux-arm64. [CLI workflows](/runtimes/cli) shows the download and first run.

## Top-level

```sh
formulon <command> [options] [--] <argument>
formulon <command> --help
formulon --version
formulon --help
```

`<command>` is `eval`, `recalc`, `dump`, `paginate`, or `profiles`. `eval`, `recalc`, `dump`, and `paginate` take exactly one positional argument (a formula for `eval`, an input path for the others) and accept these shared options; [`profiles`](#profiles) takes none. `formulon --version` prints `formulon <version>`. A positional argument of `-` reads from stdin (the formula for `eval`, the workbook for the others) and is refused on a terminal; write `./-` for a file named `-`.

| Option | Effect |
| --- | --- |
| `--profile <id>` | Excel profile for evaluation semantics. Default `win-365-en_US`; one of the 28 ids. Formula text stays en-US unless `eval` is given `--local`. It is applied when the file is loaded. An unknown id is a usage error that lists the supported ids |
| `--now <date[Thh:mm:ss]>` | Pins `NOW()`, `TODAY()`, and relative date filters to local wall time: `YYYY-MM-DD` (midnight) or `YYYY-MM-DDThh:mm:ss`, from 1900-01-01 to 9999-12-31. The pin is not written into a saved workbook |
| `-h`, `--help` | Print the command's usage to stdout and exit `0` |
| `--version` | Print the engine version and exit `0` |
| `--` | End option parsing; the next token is the positional argument even when it starts with `-` |

Options may come before or after the positional argument, but not after `--`. A value option takes its value as `--opt value` or `--opt=value`, and repeating one replaces the earlier value. Diagnostics go to stderr, prefixed with `formulon: <command>:`.

## Exit codes

A cell-level Excel error is a successful result, not a failure: the command prints it to stdout and exits `0`.

| Code | Meaning |
| --- | --- |
| `0` | Success, including formulas that evaluate to `#DIV/0!`, `#NAME?`, and other Excel errors |
| `1` | Engine failure, including an empty or corrupt input workbook |
| `64` | Usage error: unknown flag, missing formula or extra positional argument, bad option value, missing `-o`, an output extension that needs `--format` |
| `65` | Malformed input: `eval` was given a formula that does not parse |
| `66` | The input file is missing, unreadable, or a directory |
| `73` | The output file cannot be created |
| `74` | I/O error while reading or writing, including a closed stdout |

<DiagramLayers label="Exit-code convention: a cell-level Excel error exits 0, while a formula syntax error exits 65, usage errors exit 64 and engine or I/O failures exit 1 or higher" :layers="[
  { title: 'Outcome of eval · recalc · dump · paginate', nodes: [
      { label: 'Cell-level Excel error', note: 'printed to stdout · exit 0' },
      { label: 'Usage error or syntax error', note: 'bad flag (64) · unparsable formula (65) · stderr', tone: 'alt' },
      { label: 'Engine or I/O failure', note: 'stderr · exit 1, 66, 73 or 74', tone: 'alt' }
    ]
  }
]" caption="A cell-level Excel error is a result, not a failure: usage, syntax and engine errors exit non-zero." />

## `eval`

```sh
formulon eval [--json] [--local] [--repeat N] [--in FILE [--sheet S]] [shared options] [--] <formula | ->
```

Evaluates one formula and prints the result. Without `--in`, the formula runs on a new workbook at `Sheet1!A1`. The formula may be passed with or without a leading `=`, or as `-` to read it from stdin. The formula and `--in` cannot both be `-`; that combination exits with status 64.

| Flag | Effect |
| --- | --- |
| `--json` | Emit `{"format":1,"rows":[...]}` instead of plain text |
| `--local` | The formula is spelled in the `--profile` locale (separators, function names) instead of en-US |
| `--in FILE` | Evaluate at `A1` of a sheet of this `.xlsx` or `.xlsb` workbook (`-` reads it from stdin). The workbook is computed under Auto calculation and is not saved |
| `--sheet S` | With `--in`: the sheet name or 0-based index. Default: the first worksheet |
| `--repeat N` | Evaluate the formula `N` times (a positive integer) and print `formulon: eval: N iterations in <t>us` to stderr |

```sh
formulon eval '=SUM(1,2,3)'        # → 6
formulon eval --json '=1/0'         # → {"format":1,"rows":[[{"kind":"error","value":"#DIV/0!"}]]}
formulon eval '=SEQUENCE(2,2)'       # → two tab-separated rows: 1\t2 and 3\t4
echo '=1+1' | formulon eval -        # → 2
formulon eval --in book.xlsx '=SUM(A1:B2)'
formulon eval --profile mac-365-de_DE --local '=SUMME(1;2)'   # → 3
formulon eval --profile mac-365-de_DE --now 2026-10-09T09:30:00 '=NOW()'
```

Plain output is one line per result row with TAB-separated cells; `\n`, `\r`, `\t` and `\\` inside a value are escaped, as in `dump`. With `--json`, `rows` is a row-major array of arrays of `{"kind": ..., "value": ...}` objects, so a 1×1 result is a single object inside one row. `kind` is `blank`, `number`, `bool`, `text`, `error`, `array`, `ref`, `lambda`, or `picture`; `value` is `null` for blank, array, ref, lambda, and picture.

A cell-level Excel error is a result and exits `0`. A formula that does not parse is a failure: `eval` exits `65` and prints `formulon: eval: <message> at <line>:<column>` to stderr. `#NAME?` appears only for a well-formed formula that names something unknown. A missing formula exits `64`.

## `recalc`

```sh
formulon recalc [--iterative] [--threads N] [--quiet] [--json] [--format xlsx|xlsb] [shared options] <in.xlsx-or-xlsb> -o <out>
formulon recalc [--iterative] [--threads N] [--quiet] [--json] [--format xlsx|xlsb] [shared options] -o <out> -- <in.xlsx-or-xlsb>
```

Loads a workbook, recalculates every formula whether or not the file stored its value, in Manual mode as well, and writes a new workbook.

| Flag | Effect |
| --- | --- |
| `-o`, `--output PATH` | Required, non-empty output path. Must come before `--` |
| `--format xlsx\|xlsb` | Output container, for an output path whose extension is neither |
| `--iterative` | Enable iterative calculation for intentional cycles; the workbook's maximum-iteration and convergence-threshold settings are kept |
| `--threads N` | Opt into the parallel scheduler: `0` auto-detects up to 8 workers, `1` stays on the caller thread, and `2..8` sets the worker cap. Other values are a usage error. Without the flag, recalculation is serial |
| `--quiet` | Suppress the success status line; loss warnings remain visible |
| `--json` | Print `{"format":1,"status":"ok","output":PATH,"bytes":N,"warnings":[{"kind":...,"count":N}]}` on stdout and report loss warnings in `warnings` instead of stderr. Refused (exit `64`) with `-o -` |

The output container is chosen from `-o`'s extension: `.xlsx` writes OOXML and `.xlsb` writes MS-XLSB. Any other extension needs `--format xlsx|xlsb` and exits `64` without it, and `--format` must agree with a `.xlsx` or `.xlsb` extension. `-o -` writes an `.xlsx` workbook to stdout (refused on a terminal) unless `--format` says otherwise. The input format is detected from the bytes, not the extension.

The write is atomic: Formulon writes a temporary file and replaces the target only after recalculation and serialization succeed, so a failure never destroys the existing target.

On success, `recalc` prints `formulon: recalc: ok, wrote <n> bytes to '<out>'` to stderr. With `--threads`, the line also carries the scheduler statistics (`threads`, `cells_evaluated`, `sccs_processed`, `parallel_steps`, `serial_fallback_steps`, `cycle_recoveries`, `worker_threads_started`, `worker_threads_used`). stdout stays empty.

## `dump`

```sh
formulon dump [--view formulas|values|sheets|metadata] [--sheet <name | index>] [--range A1:B2] [--json] [shared options] [--] <in | ->
```

`--view` picks one of four views. The `--formulas`, `--values`, `--sheets` and `--metadata` flags are not accepted (exit `64`). `dump` opens the workbook in Manual calculation mode, so the formulas and cached values are read as the file stores them; only `--view values` recalculates first. Each plain line escapes `\n`, `\r`, `\t` and `\\`.

| View | Output |
| --- | --- |
| `--view formulas` (default) | `Sheet!A1 =formula` for every formula cell, sheet by sheet in `(row, col)` order |
| `--view values` | `Sheet!A1 <rendered value>` for every non-blank cell, after a recalculation |
| `--view sheets` | One sheet name per line in document order |
| `--view metadata` | `[definedNames]`, `[tables]`, and `[passthroughParts]` sections; an empty section still prints its header |

`--sheet S` limits `--view formulas` and `--view values` to the sheet named `S` (or the 0-based index `S`), and `--range A1:B2` to the cells in that range (on the `--sheet` sheet when both are given).

`--json` prints the selected view as one JSON object that starts with `{"format":1,...}`; `"format"` is the schema version.

For `--view formulas` and `--view values` it is `{"format":1,"sheets":[{"name":...,"kind":...,"cells":[{"ref","kind","value","formula"?}]}]}` with every formula or non-blank cell. A sheet's `kind` is `worksheet`, `chartsheet`, `dialogsheet`, `macrosheet` or `other`, and only a worksheet carries `cells`; the plain views list worksheet cells only.

With `--json`, `dump` prints the cells, and `--view` picks recalculation: `--view formulas` reports cached values, `--view values` recalculates first. `dump --view formulas --json` therefore lists every non-blank cell, and a formula cell carries its `formula`.

The `sheets` and `metadata` views keep their own objects, whose keys are camelCase (`definedNames`, `tables`, `passthroughParts`).

In `--view metadata`, a sheet-scoped name prints as `Sheet!Name formula`, and a table prints as `name display_name sheet_index ref`.

## `paginate`

```sh
formulon paginate [--sheet <name | index>] [--json] [shared options] [--] <in | ->
```

Resolves the selected worksheet's print area, automatic page breaks, and physical page count, with the workbook opened in Manual calculation mode.

`--sheet` takes a sheet name or a 0-based index, defaults to the first sheet and fails for an unknown sheet as `dump --sheet` does, and for a sheet that is not a worksheet with a message that it needs a worksheet; the break positions are zero-based; `printArea` lists A1 ranges. The output is one `key=value` line per key, and `--json` prints the same keys:

```text
name=Sheet1
pageCount=2
printArea=B2:D5
rowBreaks=50
columnBreaks=
pages=A1:B50,A51:B80
```

Lists are comma-separated, and a key with no entries prints an empty value (`columnBreaks=`). `pages` holds one A1 range per physical page. With `--json` the output is `{"format":1,"sheets":[{"name":"Sheet1","pageCount":2,"printArea":["B2:D5"],"rowBreaks":[50],"columnBreaks":[],"pages":[{"range":"A1:B50"},{"range":"A51:B80"}]}]}`; `"format"` is the schema version.

## `profiles`

```sh
formulon profiles [--json] [--]
```

Prints every supported Excel profile id, one per line, in the order the engine lists them. These are the ids `--profile` accepts. With `--json` it prints `{"format":1,"profiles":[...]}` instead. `profiles` takes no workbook and none of the shared options; any other argument is a usage error (exit `64`).

## Loss warnings

`recalc`, `dump`, and `paginate` print a warning to stderr when the loaded workbook reports non-zero read-loss counters. `recalc` also reports write-loss counters for the file it saved. Only non-zero counters appear, and the warnings never change the exit code.

| Warning line | Counters |
| --- | --- |
| `formulon: <command>: warning: XLSB read diagnostics` | `undecoded_formula_count`, `undecoded_defined_name_count`, `undecoded_part_count` |
| `formulon: <command>: warning: OOXML read diagnostics` | `skipped_feature_count`, `unknown_content_type_count` |
| `formulon: recalc: warning: XLSB write diagnostics` or `OOXML write diagnostics` | `downgraded_formula_count`, `deferred_feature_count`, `dropped_part_count`, `dropped_relationship_count`, `renumbered_part_count` |

A dropped part also drops the relationship that points at it, so `dropped_part_count` and `dropped_relationship_count` can describe the same loss; do not add them. The counters cover only the losses listed in [Container format](/api/wasm#container-format).

## Read next

- [CLI workflows](/runtimes/cli) — how the commands fit into shell pipelines.
- [CI workbook regression scenario](/scenarios/ci-regression) — full CI example.
