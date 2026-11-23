---
description: formulon コマンドラインツールのリファレンスです。eval、recalc、dump、paginate、profiles の各コマンドとオプション、終了コード、損失警告を扱います。
---

# CLI リファレンス

`formulon` バイナリは GitHub Releases の `formulon-<version>-<os>-<arch>.tar.gz` として、darwin-arm64、linux-x64、linux-arm64 向けに配布しています。ダウンロードと最初の実行は [CLI ワークフロー](/ja/runtimes/cli) を参照してください。

## トップレベル

```sh
formulon <command> [options] [--] <argument>
formulon <command> --help
formulon --version
formulon --help
```

`<command>` は `eval`、`recalc`、`dump`、`paginate`、`profiles` のいずれかです。`eval`、`recalc`、`dump`、`paginate` は位置引数を 1 つだけ取り（`eval` は数式、それ以外は入力パス）、次の共通オプションを受け付けます。[`profiles`](#profiles) は位置引数も共通オプションも取りません。`formulon --version` は `formulon <version>` を出力します。位置引数が `-` なら stdin から読み（`eval` は数式、それ以外はワークブック）、端末では拒否します。`-` という名前のファイルは `./-` と書きます。

| オプション | 効果 |
| --- | --- |
| `--profile <id>` | 評価規則に使う Excel プロファイル。既定値は `win-365-en_US` で、28 個の ID から選ぶ。`eval` に `--local` を付けない限り、数式テキストは en-US のまま。ファイルの読み込み時に適用する。不明な ID は使い方エラーになり、対応する ID の一覧を表示する |
| `--now <date[Thh:mm:ss]>` | `NOW()`、`TODAY()`、相対日付フィルターをローカル時刻に固定する。形式は `YYYY-MM-DD`（0 時）または `YYYY-MM-DDThh:mm:ss` で、範囲は 1900-01-01 から 9999-12-31。保存するワークブックには記録しない |
| `-h`、`--help` | そのコマンドの使い方を stdout に出して `0` で終了 |
| `--version` | エンジンのバージョンを出して `0` で終了 |
| `--` | オプション解析を終える。次のトークンは `-` で始まっていても位置引数として扱う |

オプションは位置引数の前後どちらにも置けますが、`--` の後には置けません。値を取るオプションは `--opt value` でも `--opt=value` でも指定でき、繰り返すと後の値で置き換わります。診断メッセージは `formulon: <command>:` を先頭に付けて stderr に出力します。

## 終了コード

セル単位の Excel エラーは失敗ではなく、正常な結果です。コマンドはその値を stdout に出力して `0` で終了します。

| コード | 意味 |
| --- | --- |
| `0` | 成功。`#DIV/0!` や `#NAME?` などの Excel エラーになった数式も含む |
| `1` | エンジンの失敗。空または壊れた入力ワークブックを含む |
| `64` | 使い方エラー。不明なフラグ、数式の不足や位置引数の過剰、不正なオプション値、`-o` の指定漏れ、`--format` が必要な出力拡張子 |
| `65` | 入力の不正。`eval` に解析できない数式を渡した |
| `66` | 入力ファイルが存在しない、読めない、またはディレクトリ |
| `73` | 出力ファイルを作れない |
| `74` | 読み書き中の I/O エラー。stdout が閉じている場合を含む |

<DiagramLayers label="終了コードの規約: セル単位の Excel エラーは exit 0、数式の構文エラーは exit 65、使い方エラーは exit 64、エンジンまたは I/O の失敗は exit 1 以上" :layers="[
  { title: 'eval・recalc・dump・paginate の結果', nodes: [
      { label: 'セル単位の Excel エラー', note: 'stdout に出力・exit 0' },
      { label: '使い方エラーと構文エラー', note: '不正なフラグや値（64）・解析できない数式（65）・stderr', tone: 'alt' },
      { label: 'エンジン / I/O 失敗', note: 'stderr・exit 1、66、73、74', tone: 'alt' }
    ]
  }
]" caption="セル内の Excel エラーは失敗ではなく結果なので、exit 0 以外になるのは使い方エラー、構文エラー、エンジン側の失敗です。" />

## `eval`

```sh
formulon eval [--json] [--local] [--repeat N] [--in FILE [--sheet S]] [shared options] [--] <formula | ->
```

1 つの数式を評価して結果を出力します。`--in` がなければ、`Sheet1!A1` を基準とする新規ワークブックで評価します。先頭の `=` の有無は問わず、`-` を渡すと stdin から読みます。数式と `--in` の両方を `-` にすることはできず、その場合は終了ステータス 64 で終わります。

| フラグ | 効果 |
| --- | --- |
| `--json` | プレーンテキストではなく `{"format":1,"rows":[...]}` の JSON で出力 |
| `--local` | 数式を en-US ではなく `--profile` のロケールの表記（区切り文字、関数名）で書く |
| `--in FILE` | この `.xlsx` または `.xlsb` ワークブックのシートの `A1` を基準に評価する（`-` なら stdin から読む）。Auto 計算で計算し、保存はしない |
| `--sheet S` | `--in` と併用。シート名または 0 始まりの番号。既定は先頭のワークシート |
| `--repeat N` | 同じ式を `N` 回（正の整数）評価し、`formulon: eval: N iterations in <t>us` を stderr に出力 |

```sh
formulon eval '=SUM(1,2,3)'        # → 6
formulon eval --json '=1/0'         # → {"format":1,"rows":[[{"kind":"error","value":"#DIV/0!"}]]}
formulon eval '=SEQUENCE(2,2)'       # → タブ区切りの 2 行: 1\t2 と 3\t4
echo '=1+1' | formulon eval -        # → 2
formulon eval --in book.xlsx '=SUM(A1:B2)'
formulon eval --profile mac-365-de_DE --local '=SUMME(1;2)'   # → 3
formulon eval --profile mac-365-de_DE --now 2026-10-09T09:30:00 '=NOW()'
```

プレーンテキストでは結果の行ごとに 1 行を出力し、セルをタブで区切ります。値の中の `\n`、`\r`、`\t`、`\\` はエスケープされ、`dump` も同じです。`--json` の `rows` は、`{"kind": ..., "value": ...}` のオブジェクトを行優先で並べた配列の配列で、1×1 の結果は 1 行の中のオブジェクト 1 つになります。`kind` は `blank`、`number`、`bool`、`text`、`error`、`array`、`ref`、`lambda`、`picture` のいずれかで、blank・array・ref・lambda・picture の `value` は `null` です。

セル単位の Excel エラーは結果であり、終了コードは `0` です。解析できない数式は失敗で、`eval` は `65` で終了し、`formulon: eval: <message> at <line>:<column>` を stderr に出力します。`#NAME?` は、構文が正しく未知の名前を含む数式にだけ現れます。数式がなければ `64` で終了します。

## `recalc`

```sh
formulon recalc [--iterative] [--threads N] [--quiet] [--json] [--format xlsx|xlsb] [shared options] <in.xlsx-or-xlsb> -o <out>
formulon recalc [--iterative] [--threads N] [--quiet] [--json] [--format xlsx|xlsb] [shared options] -o <out> -- <in.xlsx-or-xlsb>
```

ワークブックを読み込み、ファイルが値を保存しているかどうかに関係なく、Manual モードでもすべての数式を再計算して、新しいワークブックを書き出します。

| フラグ | 効果 |
| --- | --- |
| `-o`、`--output PATH` | 必須。空でない出力パスを指定し、`--` より前に置く |
| `--format xlsx\|xlsb` | 出力コンテナ。出力パスの拡張子がどちらでもないときに指定する |
| `--iterative` | 意図的な循環参照のために反復計算を有効にする。ワークブックの最大反復回数と収束しきい値はそのまま使う |
| `--threads N` | 並列スケジューラを使う。`0` は最大 8 ワーカーの自動検出、`1` は呼び出し元スレッドだけで実行、`2..8` はワーカー数の上限。それ以外の値は使い方エラー。指定しなければ直列に再計算する |
| `--quiet` | 成功時のステータス行を出さない。損失の警告は表示する |
| `--json` | `{"format":1,"status":"ok","output":PATH,"bytes":N,"warnings":[{"kind":...,"count":N}]}` を stdout に出力し、損失の警告は stderr ではなく `warnings` に入れる。`-o -` との併用は拒否される（終了ステータス `64`） |

出力コンテナは `-o` の拡張子で決まります。`.xlsx` なら OOXML、`.xlsb` なら MS-XLSB を書き出します。それ以外の拡張子では `--format xlsx|xlsb` が必要で、指定がなければ `64` で終了します。`--format` は `.xlsx` または `.xlsb` の拡張子と食い違ってはいけません。`-o -` は、`--format` がなければ `.xlsx` のワークブックを stdout に書き出します（端末では拒否します）。入力形式は拡張子ではなくバイト列から判別します。

書き込みはアトミックです。一時ファイルに書き、再計算と保存が成功してから対象を置き換えるため、失敗しても既存の対象ファイルは壊れません。

成功すると、`recalc` は `formulon: recalc: ok, wrote <n> bytes to '<out>'` を stderr に出力します。`--threads` を指定した場合は、この行にスケジューラの統計（`threads`、`cells_evaluated`、`sccs_processed`、`parallel_steps`、`serial_fallback_steps`、`cycle_recoveries`、`worker_threads_started`、`worker_threads_used`）も入ります。stdout には何も出力しません。

## `dump`

```sh
formulon dump [--view formulas|values|sheets|metadata] [--sheet <name | index>] [--range A1:B2] [--json] [shared options] [--] <in | ->
```

`--view` で 4 つのビューから 1 つを選びます。`--formulas`、`--values`、`--sheets`、`--metadata` は受け付けません（終了ステータス `64`）。`dump` はワークブックを Manual 計算モードで開くため、数式とキャッシュ値はファイルに保存されたとおりに読みます。先に再計算するのは `--view values` だけです。プレーンテキストの各行では `\n`、`\r`、`\t`、`\\` をエスケープします。

| ビュー | 出力 |
| --- | --- |
| `--view formulas`（既定） | すべての数式セルを `Sheet!A1 =formula` の形で、シートごとに `(row, col)` 順に出力 |
| `--view values` | 再計算したうえで、空でないすべてのセルを `Sheet!A1 <表示値>` の形で出力 |
| `--view sheets` | シート名を文書順に 1 行ずつ出力 |
| `--view metadata` | `[definedNames]`、`[tables]`、`[passthroughParts]` の 3 セクション。空のセクションも見出しは出力する |

`--sheet S` は `--view formulas` と `--view values` を名前が `S` のシート（または 0 始まりの番号 `S`）に、`--range A1:B2` はその範囲のセルに絞ります（両方を指定すると `--sheet` のシート上の範囲です）。

`--json` は、選んだビューを `{"format":1,...}` で始まる 1 つの JSON オブジェクトとして出力します。`"format"` はスキーマのバージョンです。

`--view formulas` と `--view values` では `{"format":1,"sheets":[{"name":...,"kind":...,"cells":[{"ref","kind","value","formula"?}]}]}` の形で、数式セルまたは空でないすべてのセルを出力します。シートの `kind` は `worksheet`、`chartsheet`、`dialogsheet`、`macrosheet`、`other` のいずれかで、`cells` を持つのはワークシートだけです。プレーンテキストのビューもワークシートのセルだけを出力します。

`--json` を付けると `dump` はセルを出力し、`--view` は再計算の有無を選びます。`--view formulas` はキャッシュ値を、`--view values` は先に再計算した値を報告します。そのため `dump --view formulas --json` は空でないすべてのセルを列挙し、数式セルには `formula` が付きます。

`sheets` と `metadata` のビューは独自のオブジェクトのままで、キーは camelCase（`definedNames`、`tables`、`passthroughParts`）です。

`--view metadata` では、シートに属する名前を `Sheet!Name formula`、テーブルを `name display_name sheet_index ref` の形で出力します。

## `paginate`

```sh
formulon paginate [--sheet <name | index>] [--json] [shared options] [--] <in | ->
```

指定したシートの印刷範囲、自動改ページ、物理ページ数を、ワークブックを Manual 計算モードで開いて解決します。

`--sheet` にはシート名か 0 始まりの番号を指定します。既定は先頭のシートで、存在しないシートは `dump --sheet` と同じように失敗します。ワークシート以外のシートは、ワークシートが必要だというメッセージで失敗します。改ページ位置は 0 始まりです。`printArea` は A1 形式の範囲を列挙します。出力はキーごとに 1 行の `key=value` で、`--json` も同じキーを出力します。

```text
name=Sheet1
pageCount=2
printArea=B2:D5
rowBreaks=50
columnBreaks=
pages=A1:B50,A51:B80
```

リストはカンマで区切り、要素のないキーは値が空になります（`columnBreaks=`）。`pages` は物理ページごとの A1 範囲です。`--json` を付けると `{"format":1,"sheets":[{"name":"Sheet1","pageCount":2,"printArea":["B2:D5"],"rowBreaks":[50],"columnBreaks":[],"pages":[{"range":"A1:B50"},{"range":"A51:B80"}]}]}` を出力します。`"format"` はスキーマのバージョンです。

## `profiles` {#profiles}

```sh
formulon profiles [--json] [--]
```

対応する Excel プロファイル ID を、エンジンが列挙する順に 1 行に 1 つ出力します。`--profile` が受け付ける ID はこれです。`--json` を付けると、代わりに `{"format":1,"profiles":[...]}` を出力します。ワークブックも共通オプションも取らず、それ以外の引数は使い方エラー（終了コード `64`）です。

## 損失の警告 {#loss-warnings}

`recalc`、`dump`、`paginate` は、読み込んだワークブックの読み込み時の損失カウンターが 0 でない場合に stderr へ警告を出します。`recalc` は保存したファイルの書き出し時の損失カウンターも報告します。出力するのは 0 でないカウンターだけで、警告によって終了コードは変わりません。

| 警告行 | カウンター |
| --- | --- |
| `formulon: <command>: warning: XLSB read diagnostics` | `undecoded_formula_count`、`undecoded_defined_name_count`、`undecoded_part_count` |
| `formulon: <command>: warning: OOXML read diagnostics` | `skipped_feature_count`、`unknown_content_type_count` |
| `formulon: recalc: warning: XLSB write diagnostics` または `OOXML write diagnostics` | `downgraded_formula_count`、`deferred_feature_count`、`dropped_part_count`、`dropped_relationship_count`、`renumbered_part_count` |

パートを破棄すると、そのパートを指す関連付けも破棄されます。そのため `dropped_part_count` と `dropped_relationship_count` は同じ損失を表す場合があり、合計してはいけません。カウンターが対象とする損失は [コンテナ形式](/ja/api/wasm#container-format) に挙げたものだけです。

## 次に読むもの

- [CLI ワークフロー](/ja/runtimes/cli) ─ シェルパイプラインへの組み込み
- [CI でワークブック回帰検査](/ja/scenarios/ci-regression) ─ CI 例
