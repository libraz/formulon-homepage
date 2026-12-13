---
description: formulon コマンドで、シェルや CI から数式の評価、.xlsx の再計算、ワークブック内容のダンプ、印刷範囲の改ページ解決を行う方法です。
---

# CLI ワークフロー

`formulon` コマンドを使うと、ホスト言語の連携コードを書かずに、シェルスクリプト、CI ジョブ、問題の再現でエンジンを動かせます。

## インストールと最初の実行

```sh
curl -LO https://github.com/libraz/formulon/releases/download/v{{ DOCS_VERSION }}/formulon-{{ DOCS_VERSION }}-linux-x64.tar.gz
tar -xzf formulon-{{ DOCS_VERSION }}-linux-x64.tar.gz
./formulon-{{ DOCS_VERSION }}-linux-x64/formulon eval '=SUM(1,2,3)'   # 6
```

アーカイブは `linux-x64`、`linux-arm64`、`darwin-arm64` 向けがあり、それぞれ `.sha256` ファイルが付いています。以下のコマンドをそのまま使うには、`formulon` バイナリを `PATH` の通った場所に置いてください。

::: info 用語: 単体バイナリ
エンジンと依存ライブラリをリンク済みの実行ファイル 1 つです。Node、Python、Formulon の共有ライブラリは不要で、必要なのは OS の C / C++ ランタイムライブラリだけです。
:::

コマンドは次の 5 つです。

- `eval`: 新規の空ワークブック、または既存ワークブックのシートの A1（`--in`）で数式を 1 つ評価する
- `recalc`: ワークブックのすべての数式を再計算し、結果を新しいファイルに書き出す
- `dump`: 数式、値、シート名、メタデータを差分を取りやすい形で出力する
- `paginate`: 1 枚のシートの印刷範囲と改ページを解決する
- `profiles`: 対応する Excel プロファイル ID を 1 行に 1 つ出力する

`eval`、`recalc`、`dump`、`paginate` は `--profile ID`（既定値は `win-365-en_US`）と `--now DATE` を受け付けます。`--now` はその実行に限り `NOW()`、`TODAY()`、相対日付フィルターの時刻を固定します。どちらもファイルには保存されません。CI では両方を指定し、ランナーのロケールや時計に結果が左右されないようにしてください。`--profile` は、どの Excel プロファイルの意味論を適用するかを選びます。`eval` に渡す数式のテキストは、`--local` でプロファイルのロケール表記だと指定しない限り en-US（カンマ区切り、英語の関数名）のままです。

`eval` の結果は 3 通りに分かれます。構文として正しい数式が未知の名前を参照する場合（`=SUMM(1)` など）はセル単位の結果で、`#NAME?` を出力して `0` で終了します。構文として解釈できない数式は、標準エラーに `formulon: eval: <message> at <line>:<column>` を出力して `65` で終了するため、スクリプトは終了コードだけで構文エラーを拒否できます。数式を渡さない呼び出しは `64` で終了します。そのほかの終了コードは `1`（空または壊れた入力ワークブックを含むエンジンの失敗）、`66`（入力ファイルが見つからない、または読めない）、`73`（出力ファイルを作成できない）、`74`（I/O エラー）です。すべてのフラグ、出力形式、終了コードは [CLI リファレンス](/ja/api/cli) にあります。

## 例

```sh
formulon --version                          # formulon <version>
formulon eval --json '=1/0'                 # {"format":1,"rows":[[{"kind":"error","value":"#DIV/0!"}]]}
echo '=SUM(1,2)' | formulon eval -          # 3
formulon eval --in input.xlsx --sheet Sheet1 '=SUM(A1:C1)'   # A1 を基点に評価し、ワークブックは保存しない
formulon recalc --profile win-365-en_US --now 2026-10-09T09:30:00 input.xlsx -o output.xlsx
formulon recalc --threads 4 input.xlsx -o output.xlsx
formulon dump --view formulas input.xlsx
formulon dump --view values output.xlsx
formulon dump --view values --sheet Sheet1 --range A1:B2 output.xlsx
formulon dump --view sheets input.xlsx
formulon dump --view metadata input.xlsx
formulon paginate --sheet Sheet1 input.xlsx   # シート名か 0 始まりの番号
formulon profiles
formulon recalc - -o - < input.xlsx > output.xlsx   # 標準入力から標準出力へ
formulon recalc --json input.xlsx -o output.xlsx    # {"format":1,"status":"ok","output":...,"bytes":N,"warnings":[...]}
```

`dump` は `--view formulas|values|sheets|metadata`（既定は `formulas`）で出力内容を選びます。`recalc`、`dump`、`paginate`、`profiles` は `--json` も受け付け、`{"format":1,` で始まる JSON オブジェクトを 1 つ出力します。`recalc --json` はその中に結果と損失警告を入れ、`-o -` との併用は終了コード `64` で拒否されます。入力パスに `-` を指定すると標準入力からワークブックを読み、`recalc -o -` は `.xlsx` を標準出力に書き出します（標準出力が端末の場合は拒否されます）。

::: tip --view values は再計算する。--view formulas は再計算しない
`dump --view values` は表示前に再計算するため、最新結果を見られます。`dump --view formulas` と `dump --view metadata` は再計算をスキップするため、安価で副作用がありません。`dump` と `paginate` は計算モードを手動にしてファイルを開き、保存されている値をそのまま表示します。`--sheet` と `--range` は `--view formulas` と `--view values` の対象を 1 枚のシートや A1 範囲に絞ります。`eval --in` は逆に Auto モードで計算するので、結果はワークブックの現在の入力値を反映します。
:::

## `--` でオプション解析を終える

どのコマンドも、`--` でオプション解析を終えられます。コマンドのオプションを `--` より前に置き、その後に位置引数を 1 つだけ渡します。`eval` では数式、`recalc`・`dump`・`paginate` では入力パスを渡します。`-` で始まる相対パスも扱えます。

```sh
formulon dump --view sheets -- -input.xlsx
formulon recalc --quiet -o output.xlsx -- -input.xlsx
```

## 出力フォーマットは -o の拡張子で決まる

`recalc` は入力ファイルではなく `-o` の拡張子から保存フォーマットを選びます。`.xlsx` なら OOXML、`.xlsb` なら MS-XLSB を書き出します。それ以外の拡張子では `--format xlsx|xlsb` が必要で、指定がないと終了コード `64` で終わります。`.xlsx` や `.xlsb` の拡張子に、食い違う `--format` は指定できません。`-o -` は、`--format` で指定しない限り `.xlsx` を標準出力に書き出します。

```sh
formulon recalc model.xlsx -o model.xlsb
formulon recalc model.xlsx -o model.out --format xlsx
```

XLSB に書き出すと、XLSX なら保持できる機能が失われたり保留されたりする場合があります。`recalc` は損失を stderr に報告します（[損失の警告](/ja/api/cli#loss-warnings)）。保持できる範囲は [ファイル形式サポート](/ja/compatibility/file-format-support) を参照してください。書き込みはアトミックなので、読み込み、再計算、保存のどこで失敗しても既存の出力先ファイルは変わりません。

入力ファイルに保存された不正な数式は読み込めます。再計算後は `#NAME?` のセルになり、コマンドは失敗しません。

`recalc` は `--threads N` を指定しない限り直列に実行します（`0` は自動検出、`1` は呼び出し元スレッドだけ、`2..8` はワーカー数の上限）。

## 反復計算

意図的な循環参照を含むワークブックでは反復計算が必要です。指定しない場合、循環のセルとそれを参照する数式は、[反復計算を無効にした循環参照](/ja/workbook/calculation-settings#iteration-off) の規則に従ってファイルに保存された値を保ち、`recalc` は `0` で終了します。

```sh
formulon recalc circular.xlsx -o circular.xlsx --iterative
```

`--iterative` は反復計算を有効にし、ワークブックに設定された最大反復回数と収束しきい値を保持します。CLI にはこの 2 つのワークブック設定を上書きするフラグがないため、`recalc` の前にワークブック側で設定してください。

反復する循環はファイルに保存された値から計算を続けます。そのため、`recalc --iterative` の出力に再び `recalc --iterative` を実行すると、Excel で開いたブックを再計算し直したときと同じく、循環がさらに進みます。

## CI での使い方

`dump --view values` と `dump --view formulas` は安定したテキストを出力するため、コミット済みの期待値ファイルと差分を取れます。スナップショットの準備と、揮発性関数や外部サービス依存の関数の扱いは [CI でワークブックの回帰を検出](/ja/scenarios/ci-regression) を参照してください。

## 次に読むもの

- [CLI リファレンス](/ja/api/cli) ─ コマンド構文
- [CI でワークブックの回帰を検出](/ja/scenarios/ci-regression) ─ スナップショット、GitHub Actions の例、レビュー方針
- [CI でワークブックの回帰を検出](/ja/scenarios/ci-regression) ─ パイプライン例
