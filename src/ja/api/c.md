---
description: Formulon の C11 ABI のリファレンスです。ライブラリのビルド、fm_workbook_t ハンドル、ポインタの所有権と有効期間の規則、関数ファミリーを扱います。
---

<script setup>
import reference from '@/data/api-reference.json'
</script>

# C API

C11 ABI は、独自の言語バインディングやネイティブホストから使うための API です。内部構造を公開しない `fm_workbook_t` ハンドルを中心とするフラットな API で、配布中の Python、CLI、WASM も同じモデルを使います。公開レコードのレイアウトも契約の一部であり、クライアントのビルドに使ったヘッダーと一致させる必要があります。

C ABI はビルド済みパッケージとしては配布していません。[ソースからビルド](/ja/development/build-from-source) し、`src/c_api/formulon_c.h` を取り込んで、`formulon_static` アーカイブ、または `-DFM_BUILD_C_API_SHARED=ON` で追加される共有ライブラリ `formulon` をリンクします。ヘッダーが完全なリファレンスです。このページでは、バインディング実装で守るべき所有権と寿命のルールと、関数群の一覧を示します。

## 最小のワークブック往復

座標はすべて 0 始まりです。`wb` の後ろの引数 `0, 0, 0` は、`Sheet1!A1` のシートインデックス、行、列を表します。失敗し得る呼び出しはすべて `fm_status_t` を確認してください。`FM_STATUS_OK`（`0`）は成功です。

```c
#include "formulon_c.h"
#include <stdint.h>
#include <stdio.h>

static void report_failure(const char *operation, fm_status_t status) {
  fprintf(stderr, "%s: %s: %s\n", operation, fm_get_status_name(status),
          fm_get_last_error_message());
}

int main(void) {
  fm_workbook_t *wb = NULL;
  uint8_t *bytes = NULL;
  size_t len = 0;
  fm_value_t value;

  fm_status_t status = fm_workbook_create_default(&wb);
  if (status != FM_STATUS_OK) { report_failure("create", status); return 1; }

  status = fm_sheet_set_formula(wb, 0, 0, 0, "=SUM(1,2,3)");
  if (status == FM_STATUS_OK) status = fm_workbook_recalc(wb);
  if (status == FM_STATUS_OK) status = fm_sheet_get_value(wb, 0, 0, 0, &value);
  if (status == FM_STATUS_OK && value.kind == FM_VAL_NUMBER) printf("%.0f\n", value.u.number);
  if (status == FM_STATUS_OK) status = fm_workbook_save(wb, &bytes, &len);
  if (status != FM_STATUS_OK) report_failure("workbook operation", status);

  /* `bytes[0..len]` をホスト側で .xlsx ファイルとして保存します。 */
  fm_buffer_destroy(bytes);
  fm_workbook_destroy(wb);
  return status == FM_STATUS_OK ? 0 : 1;
}
```

既存の `.xlsx` または `.xlsb` から始める場合は、`fm_workbook_create_default()` の代わりに `fm_workbook_load(input_bytes, input_len, &wb)` を呼びます。読み込み処理はバイト列からコンテナ形式を判別します。

`fm_workbook_create_for_profile(profile_id, &wb)` は、指定した Excel プロファイルの新規ワークブック既定値で 1 シートのワークブックを作成します。プロファイルを記録し、ロケールごとの本文用フォントとふりがな用フォント、`Normal` スタイルと最初のシート名、セル XF の配置、ふりがな設定、ページ余白、実測済みの Mac の行の高さと基本列幅を設定します。`fm_workbook_create_default()` は通常の Calibri 11 のワークブックを、`fm_workbook_create_empty()` はシートを持たないワークブックを作成します。プロファイル用ファクトリはテーマパートを書き出さないため、既定の Office テーマとして扱われます。

## シート単位の関数

C ABI にはシートのハンドルがありません。名前が `fm_sheet_` で始まる関数は、ほかの引数の前にワークブックと 0 始まりの `sheet_index` を受け取ります（`fm_sheet_set_number(wb, sheet_index, row, col, value)`）。WASM と Python の `Sheet` オブジェクトは、これらの関数をそのまま包み、インデックスを補います。`Table`、`Pivot`、`PivotCache`、`Drawing` のハンドルクラスも同じで、テーブルのインデックス、ピボットのインデックス、キャッシュ ID、オブジェクト ID を補います。`fm_workbook_*` は、ワークブック全体を対象にします。最後のシートを超える `sheet_index` は `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE` を返します。

## 所有権と参照

| 値 | 所有者 | ルール |
| --- | --- | --- |
| `fm_workbook_t *` | 呼び出し側 | `fm_workbook_destroy()` で解放します。`NULL` でも構いません。 |
| `fm_workbook_save`、`fm_workbook_save_as`、`fm_workbook_save_with_diagnostics`、`fm_sheet_snapshot_range_style`、`fm_sheet_snapshot_drawing` が返すバイト列 | 成功後の呼び出し側 | `fm_buffer_destroy()` だけで解放します。`free()` や `delete[]` は使いません。 |
| `fm_value_t.u.text` とテキスト取得結果 | ワークブック | 次の一時バッファを使う読み取りの成功、変更、ハンドル破棄の前にコピーします。 |
| エラーメッセージとコンテキスト | 現在のスレッド | 同じスレッドで次の API を呼ぶ前にコピーします。 |
| `fm_localize_formula` / `fm_canonicalize_formula` が返す数式テキスト | 現在のスレッド | 同じスレッドでどちらかの関数を次に呼ぶまで有効です。 |
| `fm_get_version()`、`fm_get_status_name()`、`fm_get_error_display_name()`、関数名、ロケール情報 | プロセス | 静的な領域です。解放しません。 |
| `fm_cell_range_t *` | 呼び出し側 | `fm_cell_range_destroy()` で解放します。スナップショット内のセルのテキストと数式は破棄まで有効です。 |
| `fm_pagination_t *` | 呼び出し側 | `fm_pagination_destroy()` で解放します。ページ分割の getter は所有済みの結果を読み取ります。 |
| `fm_sheet_evaluate_cf_range` が返す `fm_cf_results_t *` | 呼び出し側 | `fm_cf_results_destroy()` で解放します。 |
| `fm_sheet_get_precedents` / `fm_sheet_get_dependents` が返す `fm_cell_nodes_t *` | 呼び出し側 | `fm_cell_nodes_destroy()` で解放します。 |
| `fm_sheet_get_pivot_layout` が返す `fm_pivot_cells_t *` | 呼び出し側 | `fm_pivot_cells_destroy()` で解放します。 |

所有するハンドルやバッファを返す呼び出しは、検証の前に出力を `NULL`（長さは `0`）にし、失敗時もそのまま残します。`fm_buffer_destroy(NULL)` も安全なので、例のように無条件で後処理できます。

`fm_sheet_get_cells_in_range()` は `fm_cell_range_t` を使う、呼び出し側が所有するページのスナップショットを返します。ページには、値または数式を持つセルとスピルの仮想セルが行・列の順序で入ります。`fm_cell_range_get_cell_count()`、`fm_cell_range_get_cell_at()`、`fm_cell_range_next_cursor()` はワークブックの一時バッファを使わずにページを読み取ります。後続のワークブック変更はスナップショットを変更しません。成功したページはすべて `fm_cell_range_destroy()` で破棄し、次の呼び出しにはカーソルを渡してください。

## エラーとスレッド

`#DIV/0!` のようなセルレベルの Excel エラーは `FM_VAL_ERROR` という値であり、ステータスの失敗ではありません。非 0 の `fm_status_t` は、不正な入力、無効なハンドル、I/O エラーなどのホスト側の失敗を表します。`fm_get_last_error_message()` と `fm_get_last_error_context()` は同じスレッドの次の API 呼び出しで上書きされるため、その前に読み取ってください。

テキスト引数と構造体のテキストフィールドは、整形式の UTF-8 でなければなりません。サロゲートのコードポイント、冗長なエンコード、途中で切れたシーケンスは `FM_STATUS_BINDING_UTF8ENCODING_ERROR`（7002）を返し、ワークブックは変更されません。UTF-16 のテキストを持つバインディングは、孤立したサロゲートを呼び出しの前に U+FFFD へ置き換えます。インデックス、個数、アウトラインレベルの引数は、何かを変更する前に範囲を検査します。7 を超えるアウトラインレベル、セル XF テーブルの外にある `xf_index`、表示中の唯一のシートの非表示と削除は `FM_STATUS_INVALID_ARGUMENT` を返します。どのバインディングも同じステータスを報告します。データテーブル、従来の配列ブロック、ピボットテーブルを横切る行・列の挿入と削除、またはそれらやテーブルをグリッドの端より先へ押し出す挿入と削除は、データテーブルの結果範囲へのセル書き込みと同様に `FM_STATUS_PRECONDITION_FAILED` を返します。

1 つのワークブックハンドルは、同時には 1 つの外部呼び出しスレッドから使います。同じハンドルを並行して読み取り、変更、再計算してはいけません。`fm_workbook_recalc_parallel()` は 1 回の呼び出しの内部でワーカースレッドを作る場合がありますが、別々の API 呼び出しを安全にはしません。別々のハンドルは並行して使えます。

## 主な契約

`fm_workbook_get_iterative()` は `enabled`、`max_iterations`、`max_change` を出力引数に書き込みます。`fm_workbook_set_iterative()` は `fm_iterative_settings_patch_t` を受け取り、負のフィールドはその設定を変更せず、反復回数の上限を `32767` に制限します。getter は制限後の値を返します。`fm_workbook_set_pinned_now()` は時計を `fm_civil_time_t` に固定し、`fm_workbook_clear_pinned_now()` は固定を解除します。`fm_sheet_set_visibility()` は `FM_SHEET_VISIBLE`、`FM_SHEET_HIDDEN`、`FM_SHEET_VERY_HIDDEN` を受け取り、`fm_sheet_get_view()` は `fm_sheet_view_t` に 3 状態の `visibility` を返します。

ワークシートの印刷設定 API は、ページ設定、余白、印刷オプション、ヘッダー / フッター、印刷範囲、印刷タイトル、手動の行 / 列改ページを扱います（フィット印刷のフラグを持つ `fm_sheet_set_page_setup`、`fm_sheet_set_page_margins`、`fm_sheet_set_print_options`、`fm_sheet_set_header_footer`、`fm_sheet_set_print_area`、`fm_sheet_set_print_titles`、`fm_sheet_add_row_break`、`fm_sheet_add_column_break`）。`fm_sheet_get_print_options` と `fm_sheet_get_header_footer` は、印刷オプションとヘッダー / フッターを読み戻します。`_xml` で終わる設定 API（`fm_sheet_set_page_setup_xml` など）は、保存前に整形式でサイズ制限内の断片かを検証します。`fm_sheet_set_range_xf_index()` はセル書式（XF）インデックスを両端を含む矩形へ適用し、書式付きの空セルを作成します。

ピボットの `number_format`（`fm_pivot_field_spec_t`、データフィールドの spec、ピボットフィールドの setter）は、`0.00%` のような書式コードです。数字だけの文字列も、数値書式の ID ではなく書式コードとして読まれます。

テーブルやピボットのインデックスは、ほかのものを追加・削除すると変わります。`fm_workbook_get_table_runtime_id` と `fm_sheet_get_pivot_runtime_id` は、ワークブックハンドルが存在する間オブジェクトに付いて回る ID を返します（0 でなく、再利用されず、保存されません）。`fm_workbook_resolve_table_runtime_id` と `fm_sheet_resolve_pivot_runtime_id` は ID を現在のインデックスに戻し、オブジェクトが削除されていれば `FM_STATUS_NOT_FOUND` を返します。

`fm_sheet_add_pivot_field_shared_item()` はキャッシュの共有項目インデックスで手動フィルター項目を指定します。空白のピボット項目を表現できる形式で、ラベル形式の `fm_sheet_add_pivot_field_item()` に空文字列を渡しても指定できません。

外部ワークブック参照はメタデータとキャッシュ済み値を入力にします。XLSX と XLSB の読み込みは `[1]Sheet1!A1` のようなインデックス形式と、`[Book1.xlsx]Sheet1!A1` のような名前 / パス形式の両方を受け付けます。エンジンはパッケージに保存された値だけを使い、参照先のワークブックを開いたりネットワークへアクセスしたりしません。`fm_workbook_get_external_link_count()` と `fm_workbook_get_external_link()` でリンクレコードを取得し、ホスト側で互換性を確認できます。

`fm_sheet_get_pagination()` は、呼び出し側が所有する `fm_pagination_t` のスナップショットを返します。ページ数、宣言された印刷範囲、横方向 / 縦方向の改ページ位置に加えて、用紙サイズと向き、余白、印刷可能な矩形、倍率、ページ順、繰り返す印刷タイトル、物理ページごとのレイアウト、各改ページが手動かどうかを getter で取得できます。宣言された印刷範囲がない場合は範囲を空のまま返し、ページ分割は使用範囲へフォールバックします。結果は `fm_pagination_destroy()` で破棄してください。

公開レコードは固定レイアウトで、以前のヘッダーに対してコンパイルしたクライアントは再コンパイルが必要です。64 bit ターゲットでは、`fm_sheet_view_t` は 80 バイト、`fm_font_record_t` は 120、`fm_fill_record_t` は 128、`fm_cell_xf_t` は 128、`fm_sheet_format_defaults_t` は 56、`fm_column_layout_t` と `fm_row_layout_t` はそれぞれ 40 バイトです。`fm_dxf_record_t` はフォントとフィルのレコードを内包するため、それに合わせて大きくなります。`fm_cf_rule_t` の末尾には `icon_set_icons` / `icon_set_icon_count`、`fm_pivot_field_info_t` の末尾には `show_all` があります。`fm_locale_facts_t` の末尾には `collation_measured` があり、ほかのロケール情報とは別にテキスト照合の実測値を示します。このフィールドもレコードレイアウトの一部です。公開ヘッダー `formulon_c.h` を正とし、ヘッダーが変わるたびに C クライアントを再ビルドして FFI のレイアウト定義を再生成してください。フィールド順とパディングは ABI の一部です。

`fm_sheet_format_defaults_t` は `default_col_width`、`default_row_height`、`base_col_width`、`has_default_col_width`、`has_default_row_height`、`custom_height`、`zero_height` に続けて `effective_default_col_width` と `effective_default_row_height` を持ちます。列幅は、`<col width>` が持つのと同じ、列のパディングを含む保存幅で、高さはポイント単位です。`fm_sheet_get_format_defaults()` は、保存された既定値、または `base_col_width` と標準フォントから導出した値から effective フィールドを埋めます（Calibri 11・基準幅 8 の保存幅は `9.140625` で、表示は 8.43、行の高さは `102/7` ポイントです）。`fm_sheet_set_format_defaults()` は effective フィールドを無視し、負数・NaN・無限大の既定値を拒否します。

関数メタデータは構造情報で、ロケールに依存しません。Excel の表示名を必要とするホストは、プロファイル単位の関数を使います。

```c
/* ステータスの確認は省略しています。 */
const char* localized = NULL;
const char* canonical = NULL;
const char* shown = NULL;
const char* stored = NULL;
char shown_copy[256];
fm_locale_facts_t facts = {0};

fm_localize_function_name("SUM", "mac-365-de_DE", &localized);        /* "SUMME" */
fm_canonicalize_function_name(localized, "mac-365-de_DE", &canonical); /* "SUM" */
fm_localize_formula("=SUM(1.5,TRUE)", "mac-365-de_DE", &shown);
/* 次の呼び出しは shown が指すスレッドローカルバッファを再利用します。 */
snprintf(shown_copy, sizeof shown_copy, "%s", shown);
fm_canonicalize_formula(shown_copy, "mac-365-de_DE", &stored);
fm_get_locale_facts("mac-365-de_DE", &facts);
```

5 つの関数は数値のロケールコードではなくプロファイル ID を受け取ります。`fm_locale_facts_t` は区切り文字、真偽値名、日付順、通貨、`measured`、テキスト照合の実測値かを示す `collation_measured` を返します。テキスト照合の実測値を持つのは `mac-*` プロファイルだけです。

`fm_compare_text(a, b, profile_id, strength, &order)` は、`FM_COLLATION_COMPARE`、`FM_COLLATION_DYNAMIC`、`FM_COLLATION_CLASSIC_EXACT` のいずれかの規則で 2 つの UTF-8 テキストを比較し、`-1`、`0`、`1` を書き込みます。`fm_get_collation_classes(values, count, profile_id, strength, class_ids, &class_count)` は `fm_value_t` ごとに密なクラス ID を書き込みます。ID は SORT の順序で昇順に振られ、その呼び出しの中だけで意味を持ちます。C ではプロファイル ID が強度より前に来るため、JavaScript や Python とは引数の順序が異なります。比較規則とクラスの規則は [テキスト照合](/ja/compatibility/text-collation) を参照してください。

`fm_sheet_set_formula()` はセルを変更する前に数式全体を検証します。不正な数式は `FM_STATUS_PARSER_UNEXPECTED_TOKEN` を返し、既存の数式とキャッシュ状態を変更しません。XLSX または XLSB に保存済みの不正な数式は、保存されたテキストのまま読み込めます。再計算後はワークブックの読み込み失敗ではなく、セルの `#NAME?` エラー値として現れます。

名前付きスタイルは、`name`、`xf_id`、`builtin_id`、`i_level`、`hidden`、`custom_builtin` を持つ `fm_cell_style_record_t` で表します。`fm_workbook_get_cell_style()` で読み取り、`fm_workbook_set_cell_style()` で追加または置換します。`xf_id` は名前付きスタイルの `cellStyleXfs` テーブルを指します。`builtin_id` は `0..53`、カスタムスタイルでは `FM_CELL_STYLE_BUILTIN_ID_NONE` です。`i_level` は組み込みの `RowLevel_n` / `ColLevel_n` スタイルで `0..6`、それ以外では `0` です。読み取り結果の `name` はワークブックが所有し、setter は入力文字列をコピーします。

行と列のスタイル（`fm_sheet_set_column_style()`、`fm_sheet_set_row_style()` と対応する `clear` 関数）、`fm_sheet_clear_cell_xf_index()`、`fm_sheet_get_range_style_bases()` → `fm_sheet_remap_range_style()` による変更と、その取り消しに使う `fm_sheet_snapshot_range_style()` / `fm_sheet_restore_range_style()` は [ワークブック操作](/ja/workbook/operations) の規則に従います。スナップショットは不透明なバイト列で、`fm_buffer_destroy()` で解放します。テーマのスクリプト別フォント（`fm_workbook_get_theme_script_font_count()` / `_at()`、`fm_workbook_set_theme_script_font()`）は [表示とレイアウト](/ja/workbook/presentation) を参照してください。

## 関数群

ポインターの寿命は `formulon_c.h` の各宣言の近くに記載しています。次の一覧は `src/c_api/formulon_c.h` のすべての `FM_API` 宣言から生成したものです。説明列は宣言に付いた Doxygen コメントの最初の 1 文で、API 自身の英語のテキストをそのまま載せています。1 つのコメントの下にまとめて宣言された関数は、その説明を共有します。

::: info 参照元
この一覧は、ドキュメント対象 {{ reference.version }} のコアソースから生成しています。<a :href="`https://github.com/libraz/formulon/commit/${reference.source.commit}`">取得元のコミット</a>を固定し、WASM・Python・C の宣言を同じリビジョンで照合しています。デモは公開済みパッケージを使い、実行バージョンを別に表示します。
:::

### ライブラリ、診断、ログ {#library}

<ApiReferenceTable surface="c" family="library" />

### ワークブックのライフサイクルと入出力 {#lifecycle}

<ApiReferenceTable surface="c" family="lifecycle" />

### シートと構造 {#sheets}

<ApiReferenceTable surface="c" family="sheets" />

### セル {#cells}

<ApiReferenceTable surface="c" family="cells" />

### 再計算 {#calculation}

<ApiReferenceTable surface="c" family="calculation" />

### 読み取り専用の評価 {#evaluation}

<ApiReferenceTable surface="c" family="evaluation" />

### プロファイル、ロケール、テキスト {#profiles}

<ApiReferenceTable surface="c" family="profiles" />

### 定義名 {#names}

<ApiReferenceTable surface="c" family="names" />

### テーブル {#tables}

<ApiReferenceTable surface="c" family="tables" />

### 依存関係、スピル、外部リンク {#dependencies}

<ApiReferenceTable surface="c" family="dependencies" />

### シートの表示と保護 {#view}

<ApiReferenceTable surface="c" family="view" />

### 行、列、ジオメトリ {#rows-columns}

<ApiReferenceTable surface="c" family="rows-columns" />

### 表示テキスト {#display}

<ApiReferenceTable surface="c" family="display" />

### スタイル {#styles}

<ApiReferenceTable surface="c" family="styles" />

### テーマと色 {#themes}

<ApiReferenceTable surface="c" family="themes" />

### セルの結合 {#merges}

<ApiReferenceTable surface="c" family="merges" />

### コメントとハイパーリンク {#comments-links}

<ApiReferenceTable surface="c" family="comments-links" />

### スレッド形式のコメントと人物 {#threaded-comments}

<ApiReferenceTable surface="c" family="threaded-comments" />

### オートフィルター {#filters}

<ApiReferenceTable surface="c" family="filters" />

### データの入力規則 {#validation}

<ApiReferenceTable surface="c" family="validation" />

### 条件付き書式 {#conditional-formats}

<ApiReferenceTable surface="c" family="conditional-formats" />

### 画像と描画オブジェクト {#images}

<ApiReferenceTable surface="c" family="images" />

### グラフ {#charts}

<ApiReferenceTable surface="c" family="charts" />

### 印刷設定とページ分割 {#print}

<ApiReferenceTable surface="c" family="print" />

### ピボットテーブル {#pivots}

<ApiReferenceTable surface="c" family="pivots" />

### ピボットキャッシュ {#pivot-caches}

<ApiReferenceTable surface="c" family="pivot-caches" />

## 次に読むもの

- [ワークブック操作](/ja/workbook/operations) ─ 座標モデル、編集、レイアウト、メタデータ
- [表示とレイアウト](/ja/workbook/presentation) ─ 表示文字列、テーマ、スタイル、寸法、ページ分割
- [フィルターと入力規則](/ja/workbook/filters-validation) ─ AutoFilter と候補値の検証
- [コメントと画像](/ja/workbook/comments-images) ─ スレッドコメント、人物、描画オブジェクト、画像
- [再計算](/ja/workbook/recalculation) ─ 変更されたセル、反復計算、時計に依存する関数
- [ファイル形式](/ja/workbook/file-formats) ─ XLSX / XLSB の選択と保持境界
- [ソースからビルド](/ja/development/build-from-source) ─ ネイティブライブラリとツールのビルド
