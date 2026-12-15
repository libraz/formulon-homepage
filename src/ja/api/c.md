---
outline: [2, 3]
description: Formulon の C11 ABI のリファレンスです。ライブラリのビルド、fm_workbook_t ハンドル、ポインタの所有権と有効期間の規則、関数ファミリーを扱います。
---

<script setup>
import reference from '@/data/api-reference.json'
</script>

# C API

C11 ABI は、独自の言語バインディングやネイティブホストから使うための API です。内部構造を公開しない `fm_workbook_t` ハンドルを中心とするフラットな API で、配布中の Python、CLI、WASM も同じモデルを使います。レコードはサイズでバージョン管理され、値型は固定されています。詳しくは [レコードとバージョン](#records) を参照してください。

C ABI はビルド済みパッケージとしては配布していません。[ソースからビルド](/ja/development/build-from-source) し、`src/c_api/formulon_c.h` を取り込んで、`formulon_static` アーカイブ、または `-DFM_BUILD_C_API_SHARED=ON` で追加される共有ライブラリ `formulon` をリンクします。ヘッダーが完全なリファレンスです。このページでは、バインディング実装で守るべき所有権と寿命のルールと、関数群の一覧を示します。

公開するすべての宣言には `FM_API` マクロが付いています。Windows 以外では `__attribute__((visibility("default")))` に展開されます。ライブラリを hidden visibility でビルドしているためです。Windows では、ライブラリ自体をコンパイルしている間は `__declspec(dllexport)`（`FORMULON_BUILDING_DLL`）、共有ライブラリを使う側では `__declspec(dllimport)`（`FORMULON_SHARED`）、それ以外は空です。共有ライブラリを使う側は `FORMULON_SHARED` を定義し、`formulon_static` アーカイブをリンクする側はどちらのマクロも定義しません。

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
  if (status == FM_STATUS_OK) status = fm_sheet_get_value(wb, 0, 0, 0, &value);
  if (status == FM_STATUS_OK && value.kind == FM_VALUE_KIND_NUMBER) printf("%.0f\n", value.u.number);
  if (status == FM_STATUS_OK) status = fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len);
  if (status != FM_STATUS_OK) report_failure("workbook operation", status);

  /* `bytes[0..len]` をホスト側で .xlsx ファイルとして保存します。 */
  fm_buffer_destroy(bytes);
  fm_workbook_destroy(wb);
  return status == FM_STATUS_OK ? 0 : 1;
}
```

既存の `.xlsx` または `.xlsb` から始める場合は、`fm_workbook_create_default()` の代わりに `fm_workbook_load(input_bytes, input_len, NULL, &wb)` を呼びます。`NULL` の代わりに `profile_id` を設定した `fm_load_options_spec_t` を渡すと、数式を再計算待ちにせずにプロファイルを指定して読み込みます。読み込み処理はバイト列からコンテナ形式を判別します。

`fm_workbook_create_for_profile(profile_id, &wb)` は、指定した Excel プロファイルの新規ワークブック既定値で 1 シートのワークブックを作成します。プロファイルを記録し、ロケールごとの本文用フォントとふりがな用フォント、`Normal` スタイルと最初のシート名、セル XF の配置、ふりがな設定、ページ余白、実測済みの Mac の行の高さと基本列幅を設定します。`fm_workbook_create_default()` は通常の Calibri 11 のワークブックを、`fm_workbook_create_empty()` はシートを持たないワークブックを作成します。プロファイル用ファクトリはテーマパートを書き出さないため、既定の Office テーマとして扱われます。

`FM_CALC_MODE_AUTO`（既定）のワークブックでは、値の読み取りが再計算待ちのセルを先に再計算します。そのため上の読み取りに `fm_workbook_recalc()` は要りません。`fm_workbook_recalc()` は再計算待ちのセルを今すぐ計算する呼び出しとして残り、`FM_CALC_MODE_MANUAL` では読み取りがキャッシュ値を返します。

## レコードとバージョン {#records}

先頭のメンバーが `uint32_t struct_size` の構造体はレコードです。呼び出し側は、コンパイル時の型の `sizeof` を `struct_size` に設定します。入力レコードにも出力レコードにも当てはまり、`FM_STRUCT_INIT(T)` で設定できます。C では初期化子 `{.struct_size = sizeof(T)}` に、C++ では `fm_struct_init<T>()` の呼び出しに展開されます。どちらもほかのフィールドは 0 です。

```c
fm_defined_name_t name = FM_STRUCT_INIT(fm_defined_name_t);
name.name = "Rate";
name.formula = "=0.05";
name.local_sheet_id = -1; /* ワークブックスコープ */
fm_status_t status = fm_workbook_set_defined_name(wb, &name);
```

セルの矩形は、どこでも値型の `fm_cell_rect_t`（`first_row`、`first_col`、`last_row`、`last_col`。両端を含む 0 始まり）に統一されています。角が逆順だったりグリッドの外にあったりする矩形は、正規化されずに拒否されます。

`_spec_t` 入力の省略可能な真偽値は `fm_tristate_t` です。

| 値 | 数値 | 意味 |
| --- | --- | --- |
| `FM_TRISTATE_DEFAULT` | 0 | Excel の既定 |
| `FM_TRISTATE_FALSE` | 1 | 偽 |
| `FM_TRISTATE_TRUE` | 2 | 真 |

読み取りレコードと `_patch_t` の真偽値は、これまでどおり 0 か 1 の `int32_t` です。

結果レコードで値のない文字列は `""` ではなく `NULL` です。該当するフィールドには次のものがあります。

- `fm_comment_t.author`
- `fm_filter_column_t.val_iso` / `max_val_iso`
- `fm_sort_condition_t.custom_list`
- `fm_chart_data_info_t.category_number_format`
- `fm_chart_data_series_info_t.x_number_format`
- `fm_dxf_t.alignment_xml` / `protection_xml`
- `fm_shape_info_t.preset_geometry`

値が存在しないことの表し方は、形ごとに 1 つに決まっています。

| 形 | 表し方 |
| --- | --- |
| 名前、id、セルをキーにする読み取り | 結果の前に `int32_t *out_present` を取り、何も一致しなければ `*out_present == 0` で成功を返します。 |
| 省略可能な文字列 | `NULL` として読めます。その文字列が関数の唯一の結果であるときは `out_present` が並びます。 |
| レコード内の省略可能な数値 | その前に `int32_t has_<field>` フラグがあります。 |
| 省略可能な列挙値 | `FM_<TYPE>_ABSENT` メンバー（-1）として読めます。 |

存在しないことを NaN で表すフィールドはありません。

パッチレコードは、値のほかにキーごとの `<key>_op` メンバーを持ちます。

| 操作 | 効果 |
| --- | --- |
| `FM_PATCH_OP_KEEP`（0） | そのキーに触れません。 |
| `FM_PATCH_OP_SET` | 値を書き込みます。 |
| `FM_PATCH_OP_CLEAR` | 削除します。受け付けるのは消去できるキーだけで、それ以外では `FM_STATUS_INVALID_ARGUMENT` を返します。 |

ゼロ初期化したパッチは何も変更せず、すべてのキーを検査してから適用します。すべての `_patch_t` レコード（`fm_iterative_settings_patch_t`、`fm_page_setup_patch_t`、`fm_sheet_view_patch_t`、`fm_sheet_format_defaults_patch_t`、`fm_pivot_field_patch_t`、`fm_pivot_item_patch_t`、`fm_chart_series_patch_t` など）がこの形です。

```c
fm_iterative_settings_patch_t p = FM_STRUCT_INIT(fm_iterative_settings_patch_t);
p.max_iterations_op = FM_PATCH_OP_SET;
p.max_iterations = 500;               /* 残りのフィールドは FM_PATCH_OP_KEEP (0) のまま */
fm_status_t status = fm_workbook_update_iterative(wb, &p);
```

ライブラリが最初に定めたレコードのレイアウトより小さい `struct_size` は `FM_STATUS_INVALID_ARGUMENT` を返します。それより大きい値では、ライブラリが知っているフィールドの範囲だけを読み書きし、出力レコードの `struct_size` は書き換えません。レコードにフィールドが増えるのは末尾だけです。それ以外の構造体（座標、`fm_value_t`、`fm_color_t`、矩形、配列の要素、値として埋め込まれる構造体）は値型で、固定されています。フィールドの追加、削除、並べ替えは起きません。

`FM_VERSION_MAJOR`、`FM_VERSION_MINOR`、`FM_VERSION_PATCH`、`FM_VERSION_NUMBER` はヘッダーのバージョンをコンパイル時に、`fm_get_version()` と `fm_get_version_number()` はリンクしたライブラリのバージョンを実行時に返します。`FM_CHECK_VERSION()` は、リンクしたライブラリのメジャーとマイナーがヘッダーと同じとき非 0 です。

0.19 で削除した関数と、シグネチャが変わった関数は、[アップグレードガイド](/ja/api/upgrading#c-abi)の C ABI の節にまとめ、そこから全体の表にリンクしています。

## シート単位の関数

C ABI にはシートのハンドルがありません。名前が `fm_sheet_` で始まる関数は、ほかの引数の前にワークブックと 0 始まりの `sheet_index` を受け取ります（`fm_sheet_set_number(wb, sheet_index, row, col, value)`）。WASM と Python の `Sheet` オブジェクトは、これらの関数をそのまま包み、インデックスを補います。`Table`、`Pivot`、`PivotCache`、`Drawing` のハンドルクラスも同じで、テーブルのインデックス、ピボットのインデックス、キャッシュ ID、オブジェクト ID を補います。`fm_workbook_*` は、ワークブック全体を対象にします。最後のシートを超える `sheet_index` は `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE` を返します。

## ポインタの有効期間 {#lifetimes}

関数が返すポインタは 5 つの有効期間クラスのどれかに属し、宣言のコメントにある `Lifetime:` の行が、次の 3 つの語のどれかでそのクラスを示します。

| 有効期間 | 意味 |
| --- | --- |
| `static` | プロセスの静的な領域を指します。解放しません。 |
| `transient` | 無効になりうる次の API 呼び出しまでの間だけ有効です。どの呼び出しが該当するかは次のビューのクラスによって決まり、API が示す変更、同じハンドルでの次の読み取りの成功、ハンドルの破棄、同じスレッドでの次の API 呼び出しのいずれかです。保持するにはコピーします。 |
| `owned (until <destroy fn>)` | 呼び出し側が所有し、`fm_workbook_destroy`、`fm_buffer_destroy`、`fm_cell_range_destroy` など、示された関数で解放します。 |

この 3 つの語の背後にある 5 つのクラスは次のとおりです。

| クラス | 語 | 有効期間 |
| --- | --- | --- |
| モデル参照ビュー | `transient` | ワークブックが所有するモデルの領域を指します。その API が示す無効化の変更まで、または `fm_workbook_destroy` まで有効です。 |
| 読み取りスクラッチ参照ビュー | `transient` | ハンドルごとの一時的な読み取り用領域を指します。同じハンドルでスクラッチを使う次の読み取りが成功すると無効になりうるもので、検証で拒否された呼び出しはこの領域を更新しません。変更とハンドルの破棄でも無効になります。 |
| 所有スナップショット | `owned (until <destroy fn>)` | 別に所有される不透明な結果ハンドルを通して返されます。その結果を破棄するまで有効です。 |
| 静的ビュー | `static` | プロセスの静的な領域を指し、プログラムの終了まで有効です。 |
| スレッドローカルビュー | `transient` | 呼び出しスレッドが所有する領域を指します。同じスレッドでの次の API 呼び出しまで有効です。 |

モデル参照ビューと読み取りスクラッチ参照ビューは、呼び出し側のために確保されることがなく、解放もしません。無効になる正確な境界は各宣言の契約に含まれており、C のポインタ型からは推測できません。

主な値の有効期間は次のとおりです。

| 値 | 有効期間 |
| --- | --- |
| `fm_workbook_t *` | owned（`fm_workbook_destroy` まで）。`NULL` でも構いません。 |
| `fm_workbook_save`、`fm_workbook_save_with_diagnostics`、`fm_sheet_snapshot_range_xfs`、`fm_sheet_snapshot_drawing` が返すバイト列 | owned（`fm_buffer_destroy` まで）。`free()` や `delete[]` は使いません。 |
| `fm_value_t.u.text` とテキスト取得結果 | transient。次の読み取りの成功、変更、ハンドル破棄の前にコピーします。 |
| エラーメッセージとコンテキスト、`fm_localize_formula` / `fm_canonicalize_formula` が返す数式テキスト | transient。スレッドごとで、同じスレッドの次の API 呼び出し（数式テキストはどちらかの関数の次の呼び出し）まで有効です。 |
| `fm_get_version()`、`fm_get_status_name()`、`fm_get_error_display_name()`、関数名、ロケール情報 | static |
| `fm_cell_range_t *`、`fm_pagination_t *`、`fm_cf_results_t *`、`fm_cell_nodes_t *`、`fm_pivot_report_t *` | owned（それぞれ `fm_cell_range_destroy`、`fm_pagination_destroy`、`fm_cf_results_destroy`、`fm_cell_nodes_destroy`、`fm_pivot_report_destroy` まで）。スナップショットから読んだ文字列は破棄まで有効です。 |

所有するハンドルやバッファを返す呼び出しは、検証の前に出力を `NULL`（長さは `0`）にし、失敗時もそのまま残します。`fm_buffer_destroy(NULL)` も安全なので、例のように無条件で後処理できます。

`fm_sheet_get_cells_in_range()` は `fm_cell_range_t` を使う、呼び出し側が所有するページのスナップショットを返します。ページには、値または数式を持つセルとスピルの仮想セルが行・列の順序で入ります。`fm_cell_range_get_cell_count()`、`fm_cell_range_get_cell_at()`、`fm_cell_range_next_cursor()` はワークブックの一時バッファを使わずにページを読み取ります。後続のワークブック変更はスナップショットを変更しません。成功したページはすべて `fm_cell_range_destroy()` で破棄し、次の呼び出しにはカーソルを渡してください。

## エラーとスレッド

`#DIV/0!` のようなセルレベルの Excel エラーは `FM_VALUE_KIND_ERROR` という値であり、ステータスの失敗ではありません。非 0 の `fm_status_t` は、不正な入力、無効なハンドル、I/O エラーなどのホスト側の失敗を表します。

Auto モードの値の読み取りは先に再計算するため、再計算のステータス（`FM_STATUS_GRAPH_*`、4000〜4006）を返すこともあります。進捗コールバックの中から呼ぶと `FM_STATUS_GRAPH_RECALC_REENTRANT`（4005）です。失敗した計算が終えていないセルは再計算待ちのまま残るので、次の読み取りで再試行されます。

ヘッダーのドキュメントに `Counted edit` と書かれたエントリーは、ワークブックが循環参照を含み、呼び出し後の計算モードが `FM_CALC_MODE_AUTO` か `FM_CALC_MODE_AUTO_NO_TABLE` のとき、変更を適用したあとに計算します（[循環参照を含むワークブックの計算](/ja/workbook/calculation-settings#cycle-calculation) を参照）。変更の前に再計算待ちのセルが計算されることもあり、変更自体が拒否された場合も同じです。変更を適用したあとに計算が失敗すると、エントリーは計算のステータス（`FM_STATUS_EVAL_*` や `FM_STATUS_GRAPH_*` のコード、`FM_STATUS_OUT_OF_MEMORY` など）を返します。変更は適用されたままで、`fm_get_last_error_context()` には `edit=applied` が含まれます。counted edit は、呼び出したスレッドの上で進捗コールバックとホスト関数のコールバックを実行することがあります。再計算の中やホスト関数のコールバックの中から呼ぶと、計算モードにかかわらず、引数の検査のあとに `FM_STATUS_GRAPH_RECALC_REENTRANT`（4005）を返し、何も適用しません。

`fm_get_last_error_message()` と `fm_get_last_error_context()` は同じスレッドの次の API 呼び出しで上書きされるため、その前に読み取ってください。

### 入力と上限の失敗

テキスト引数と構造体のテキストフィールドは、整形式の UTF-8 でなければなりません。UTF-16 のテキストを持つバインディングは、孤立したサロゲートを置き換えずに渡すため、その呼び出しも同じく拒否されます。インデックス、個数、アウトラインレベルの引数は、何かを変更する前に範囲を検査します。

| 条件 | 結果 |
| --- | --- |
| テキスト中のサロゲートのコードポイント、冗長なエンコード、途中で切れたシーケンス | `FM_STATUS_BINDING_UTF8ENCODING_ERROR`（7002）。ワークブックは変更されません |
| 7 を超えるアウトラインレベル | `FM_STATUS_INVALID_ARGUMENT` |
| 表示中の唯一のシートの非表示と削除 | `FM_STATUS_INVALID_ARGUMENT` |
| セル XF テーブルの外にある `xf_index` | `FM_STATUS_INDEX_OUT_OF_RANGE` |
| Excel の制限ではないエンジン独自の上限（大きすぎる入力や予算を超える入力、大きすぎるアーカイブのエントリ、多すぎるアーカイブのパーツ、134,217,728 セルを超える書式付きの範囲） | `FM_STATUS_SECURITY_RESOURCE_LIMIT`（6005）。`fm_get_last_error_context()` に `part=<name> requested=<n> limit=<n>` が入ります |
| 圧縮率の検査 | `FM_STATUS_IO_ZIP_BOMB` |
| データテーブル、従来の配列ブロック、ピボットテーブルを横切る行・列の挿入と削除、またはそれらやテーブルをグリッドの端より先へ押し出す挿入と削除 | `FM_STATUS_PRECONDITION_FAILED` |
| データテーブルの結果範囲へのセル書き込み | `FM_STATUS_PRECONDITION_FAILED` |

どのバインディングも同じステータスを報告します。バインディング用の 7000〜7004 は、無効なハンドル、NULL ポインタ、UTF-8、コールバック、WASM の初期化のステータスです。コマンドラインはステータスではなく終了コードで失敗を伝えます。

### 引数の検査

引数は、それが指す対象で判定し、検査はハンドル、トップレベルのポインター、シートのインデックス、残りの引数の順に行います。

| 条件 | 結果 |
| --- | --- |
| 最後のシートより先を指すシートのインデックス | `FM_STATUS_SHEET_INDEX_OUT_OF_RANGE`（10） |
| ほかのコレクションの末尾を超えるインデックス | `FM_STATUS_INDEX_OUT_OF_RANGE`（13） |
| 範囲外の座標や数量 | `FM_STATUS_INVALID_ARGUMENT` |
| NULL のトップレベルのポインター | `FM_STATUS_BINDING_NULL_POINTER` |
| 値が必須のレコードの中の NULL のポインターや文字列 | `FM_STATUS_INVALID_ARGUMENT` |

引数エラーのメッセージは C のパラメーター名またはフィールド名で始まり（`max_iterations must be in 1..32767`）、関数名は含みません。メッセージは表示用で、比較には使いません。成功した呼び出しの後、`fm_get_last_error_message()` は空になります。

自然キーによる読み取り（定義名、ハイパーリンク、人物）は、キーがなければ `out_present = 0` を返します。存在しないキーでレコードを削除すると `FM_STATUS_NOT_FOUND` を返します。

### スレッド

1 つのワークブックハンドルは、同時には 1 つの外部呼び出しスレッドから使います。同じハンドルを並行して読み取り、変更、再計算してはいけません。

値の読み取りは計算を行うことがあるため、所有スレッドの規則は変更と同じように読み取りにも及びます。`FM_CALC_MODE_AUTO` と `FM_CALC_MODE_AUTO_NO_TABLE` では、読み取りが先に dirty なセルを再計算し、進捗コールバックを呼び出すことがあります。`fm_workbook_recalc_parallel()` は 1 回の呼び出しの内部でワーカースレッドを作る場合がありますが、別々の API 呼び出しを安全にはしません。別々のハンドルは並行して使えます。

### 数式の構文エラー {#parse-errors}

解析できない数式は、数式が入る次のすべての入口でパーサーのステータス（1000〜1014）を返します。

- セルの数式
- アドホックな評価
- 定義名
- 条件付き書式と入力規則の数式
- テーブル列の数式
- ピボットの集計フィールドと項目
- `fm_workbook_parse_reference`
- `fm_localize_formula`
- `fm_canonicalize_formula`

`fm_get_last_parse_error(int32_t *out_present, fm_parse_error_info_t *out)` は、呼び出しスレッドでの失敗の位置を読み取ります。先に `out->struct_size` を設定してください。戻り値はどちらの場合も `FM_STATUS_OK` です。

| 直前の呼び出し | `*out_present` | `*out` |
| --- | --- | --- |
| 構文エラーを記録した | `1` | 位置が入ります。 |
| 記録がない | `0` | `struct_size` より後のフィールドはすべて 0 になります。 |

ほかの呼び出しはこの記録を消すので、失敗した呼び出しの直後に読みます。

`fm_parse_error_info_t` は次のフィールドを持ちます。

| フィールド | 意味 |
| --- | --- |
| `code` | `fm_parse_error_code_t`、0〜36。 |
| `start`、`end` | 渡したテキストの UTF-16 コードユニット位置。`end` は含みません。 |
| `line`、`column` | 1 始まり。 |

レコード引数では、`fm_get_last_error_context()` がフィールド名（`field=formula2`）を示します。`#NAME?` は、構文が正しく未知の名前を含む数式にだけ使われます。

ステータスはパースエラーコードから決まります。

| ステータス | パースエラーコード |
| --- | --- |
| `FM_STATUS_PARSER_UNTERMINATED_STRING`（1001） | `LEXER_UNTERMINATED_STRING` |
| `FM_STATUS_PARSER_INVALID_NUMBER`（1003） | `LEXER_INVALID_NUMBER_LITERAL` |
| `FM_STATUS_PARSER_INVALID_REFERENCE`（1004） | `LEXER_INVALID_REFERENCE`、`INVALID_REFERENCE`、`INVALID_RANGE` |
| `FM_STATUS_PARSER_INVALID_SHEET_NAME`（1005） | `LEXER_UNTERMINATED_SHEET_QUOTE` |
| `FM_STATUS_PARSER_MISMATCHED_BRACKETS`（1006） | `UNBALANCED_BRACKETS`、`UNBALANCED_BRACES`、`EXPECTED_CLOSE_PAREN` |
| `FM_STATUS_PARSER_EXCESSIVE_NESTING`（1007） | `NESTED_FORMULA_TOO_DEEP` |
| `FM_STATUS_PARSER_INVALID_ARRAY_LITERAL`（1009） | `ARRAY_ROW_MISMATCH`、`EXPECTED_COMMA_OR_SEMI_IN_ARRAY` |
| `FM_STATUS_PARSER_INVALID_STRUCT_REF`（1010） | `STRUCTURED_REF_INVALID` |
| `FM_STATUS_PARSER_BOM_NOT_SUPPORTED`（1013） | `ENTRY_BOM_NOT_SUPPORTED` |
| `FM_STATUS_PARSER_TOO_MANY_ERRORS`（1014） | `TOO_MANY_ERRORS` |
| `FM_STATUS_PARSER_UNEXPECTED_TOKEN`（1000） | 上記以外のすべてのコード。表にない `LEXER_*`、`UNEXPECTED_TOKEN`、`UNEXPECTED_EOF`、`LET_*` と `LAMBDA_*`、`ENTRY_*` の拒否を含みます |

1002、1008、1011、1012 は構文エラーでは返りません。

## 主な契約

### 動詞と単一のパーツ

4 つの動詞には固定の意味があります。

| 動詞 | 意味 |
| --- | --- |
| `remove` | 1 つの要素を削除し、その要素がなければ `FM_STATUS_NOT_FOUND` を返します。範囲をキーにする場合（`fm_sheet_remove_merge`、`fm_sheet_remove_hyperlink`）は、その範囲と交差するすべての要素を削除します。 |
| `clear` | コレクションを空にし、すでに空なら何もしません。 |
| `reset` | 1 つのプロパティを既定値に戻します。 |
| `set` | 単一のパーツ（シートの保護やオートフィルター、グラフの凡例、固定した時計）を、レコードを渡すと置き換え、`NULL` を渡すと削除します。パーツがなければ `NULL` は何もしません。 |

`update_<x>` は `_patch_t` を単一のパーツにマージします。

キーごとに 1 つのパーツ（行または列の改ページ）は、レコードと並べてキーを取り、`NULL` でそのキーの要素を削除します。要素がなければ何もしません。

### プロファイルと色

`fm_workbook_get_profile_id()` と `fm_workbook_set_profile_id()` は、Excel プロファイルを ID 文字列（`{mac,win}-365-<locale>`、28 個）で読み取り・選択します。getter が返すポインタは static です。

レコードの色のフィールドはすべて `fm_color_t`（`kind`、AARRGGBB の `argb`、`theme`、`tint`、`indexed`）です。テーマ色・インデックス色・自動色はセレクターなので `fm_workbook_resolve_color` で実色にします。

グラフと図形の塗りと線の色は `fm_drawing_color_t` で、`fm_color_t` の `base`、`transforms` と `transform_count`、`has_` フラグ付きの描画結果 `resolved` と `resolved_transparency_pct` を持ちます。

### 反復計算と固定した時計

`fm_workbook_get_iterative()` は `enabled`、`max_iterations`、`max_change` を `fm_iterative_settings_info_t` に書き込みます。`fm_workbook_update_iterative()` は `fm_iterative_settings_patch_t` を受け取り、`FM_PATCH_OP_KEEP`（ゼロ値）のフィールドはその設定を変更せず、`FM_PATCH_OP_SET` は値を書き込みます。`max_iterations` は 1..32767 でなければならず、0 や上限を超える値は丸められずに `FM_STATUS_INVALID_ARGUMENT` を返します。

`fm_workbook_set_pinned_now()` は時計を `fm_civil_time_t` に固定し、`NULL` を渡すと固定を解除します。

`fm_workbook_set_calc_mode()` と、反復計算、プロファイル、固定した時刻、日付システム、互換性バージョン、完全精度の各 setter は counted edit です。循環参照を含むワークブックでは、計算モードが自動の間はこれらも計算し、`FM_CALC_MODE_AUTO` か `FM_CALC_MODE_AUTO_NO_TABLE` を選んだときも計算します。`FM_CALC_MODE_MANUAL` を選んだときは計算しません。複数の編集を 1 回の計算にまとめるには、計算モードを控えてから手動を選び、編集を済ませてモードを戻します。

```c
int32_t mode = 0;
fm_workbook_get_calc_mode(wb, &mode);
fm_workbook_set_calc_mode(wb, FM_CALC_MODE_MANUAL);
/* edits */
fm_status_t rc = fm_workbook_set_calc_mode(wb, mode); /* calculates once */
```

`fm_sheet_get_circular_reference_count()` と `fm_sheet_get_circular_reference_at()` は、シート上で解決されていない循環参照に含まれるセルを行優先の順に返します。読み込んだワークブックは、再計算の前からこの一覧を持っています。

### ワークブックの保存場所

`fm_workbook_get_location()` はワークブックの保存場所を `fm_workbook_location_t`（`directory` はフォルダーがなければ `NULL`、それと `file_name`。未設定なら `out_present` が 0）に読み込み、`fm_workbook_set_location()` はそれを設定し、`NULL` で解除します。フォルダーは POSIX、ドライブ（`C:/a`）、UNC（`//server/share/a`）のいずれかの正規形で保持します。

保存場所はメタデータで、次の値がこの値に従います。

- `CELL("filename")`
- ほかのシートを指す `CELL("address")`
- `Book.xlsx!Name` という書き方
- 保存ファイルに書くフォルダーのパスとハイパーリンクの相対パス

### シートの表示状態とビュー

`fm_sheet_set_visibility()` は `FM_SHEET_VISIBILITY_VISIBLE`、`FM_SHEET_VISIBILITY_HIDDEN`、`FM_SHEET_VISIBILITY_VERY_HIDDEN` を受け取り、`fm_sheet_get_visibility()` が 3 状態の値を読み取ります。

`fm_sheet_get_view()` は `fm_sheet_view_info_t` を埋め、`fm_sheet_update_view()` は `fm_sheet_view_patch_t` を受け取ります。固定しない分割は `split_x_twips` / `split_y_twips`（twips 単位の位置で、その軸に分割がなければ `0`）です。新しいワークブックの最初のシートは `tab_selected` が 1 です。

### 印刷設定 API

ワークシートの印刷設定 API は、ページ設定、余白、印刷オプション、ヘッダー / フッター、印刷範囲、印刷タイトル、手動の行 / 列改ページを扱います（フィット印刷のフラグを持つ `fm_sheet_update_page_setup`、`fm_sheet_update_page_margins`、`fm_sheet_update_print_options`、`fm_sheet_update_header_footer`、`fm_sheet_set_print_area`、`fm_sheet_set_print_titles`、`fm_sheet_set_row_break`、`fm_sheet_set_column_break`）。`fm_sheet_get_print_options` と `fm_sheet_get_header_footer` は、印刷オプションとヘッダー / フッターを読み戻します。

`_xml` で終わる設定 API（`fm_sheet_set_page_setup_xml` など）は、保存前に整形式でサイズ制限内の断片かを検証します。

### 範囲の書式とセル数の上限

`fm_sheet_set_range_xf_index()` はセル書式（XF）インデックスを、両端を含む 134,217,728 セルまでの矩形へ適用します。それより大きく、行全体でも列全体でもない矩形は、`xf_index` の検査（`FM_STATUS_INDEX_OUT_OF_RANGE`）の後に `FM_STATUS_SECURITY_RESOURCE_LIMIT` を返し、何も変わりません。行全体や列全体は行・列の書式として書き込み、セルを増やしません。`fm_sheet_remap_range_xfs()` も同じ上限に従います。

### ハイパーリンク

`fm_sheet_set_hyperlink(wb, sheet_index, hl)` は、覆う矩形を `hl->rect` に持つリンクを受け取ります。セルの引数はなく、`hl` に `NULL` は渡せません。矩形がちょうど一致するリンクはその場で置き換え、それ以外は末尾に追加し、重なり合うリンクは共存します。

矩形のすべてのセルに Excel の「ハイパーリンク」セルスタイル（標準のフォントに下線とテーマ色 10。塗りつぶし、表示形式、罫線、配置、保護は保持）が付き、左上のセルが空なら `display`、なければ格納したリンク先、なければ `location` を書き込みます。

`fm_sheet_remove_hyperlink(wb, sheet_index, range)` は `range` と交わるリンクをすべて、それぞれ丸ごと削除し、削除したリンクの矩形のすべてのセルをセル書式 0 に戻します。残っているリンクが覆うセルも戻ります。交わるリンクがなければ `FM_STATUS_NOT_FOUND` です。書式を付ける矩形が 134,217,728 セルを超え、列全体でも行全体でもない場合は `FM_STATUS_SECURITY_RESOURCE_LIMIT` を返し、何も変わりません。

`fm_sheet_insert_hyperlink_at()` と `fm_sheet_remove_hyperlink_at()` は、シートのハイパーリンク一覧（`fm_sheet_get_hyperlink_at()` の順）での位置でリンクを 1 つ指定し、一覧だけを編集します。セルの文字列も書式も書き込まず、リンク先はそのまま格納します。`index` が件数と等しければ末尾に追加します。

### ピボット項目と数値書式

`fm_sheet_add_pivot_field_item_by_cache_index()` はキャッシュの共有項目インデックスで手動フィルター項目を指定します。空白のピボット項目を表現できる形式で、ラベル形式の `fm_sheet_add_pivot_field_item()` に空文字列を渡しても指定できません。

ピボットの `number_format`（`fm_pivot_data_field_t` と `fm_pivot_field_patch_t`）は、`0.00%` のような書式コードです。数字だけの文字列も、数値書式の ID ではなく書式コードとして読まれます。

### ランタイム ID

テーブルやピボットのインデックスは、ほかのものを追加・削除すると変わります。`fm_sheet_get_table_runtime_id` と `fm_sheet_get_pivot_runtime_id` は、ワークブックハンドルが存在する間オブジェクトに付いて回る ID を返します（0 でなく、再利用されず、保存されません）。`fm_workbook_resolve_table_runtime_id` と `fm_sheet_resolve_pivot_runtime_id` は ID を現在のインデックスに戻し、オブジェクトが削除されていれば `FM_STATUS_NOT_FOUND` を返します。

### 外部ワークブック参照

外部ワークブック参照はメタデータとキャッシュ済み値を入力にします。XLSX と XLSB の読み込みは `[1]Sheet1!A1` のようなインデックス形式と、`[Book1.xlsx]Sheet1!A1` のような名前 / パス形式の両方を受け付けます。エンジンはパッケージに保存された値だけを使い、参照先のワークブックを開いたりネットワークへアクセスしたりしません。`fm_workbook_get_external_link_count()` と `fm_workbook_get_external_link_at()` でリンクレコードを取得し、ホスト側で互換性を確認できます。

### ページ分割

`fm_sheet_paginate()` は、呼び出し側が所有する `fm_pagination_t` のスナップショットを返します。ページ数、宣言された印刷範囲、横方向 / 縦方向の改ページ位置に加えて、用紙サイズと向き、余白、印刷可能な矩形、倍率、ページ順、繰り返す印刷タイトル、物理ページごとのレイアウト、各改ページが手動かどうかを getter で取得できます。宣言された印刷範囲がない場合は範囲を空のまま返し、ページ分割は使用範囲へフォールバックします。結果は `fm_pagination_destroy()` で破棄してください。

### FFI のレイアウト

FFI のレイアウトでレコードを写すバインディングは、フィールドの順序、サイズ、パディングを `formulon_c.h` から取ります。ヘッダーが正です。レコードの `struct_size` はクライアントがコンパイルしたときのレイアウトを表すため、古いヘッダーでビルドしたクライアントも新しいライブラリでそのまま動きます。値型のレイアウトは変わりません。`fm_locale_facts_info_t` は `collation_measured` を持ち、実測したテキスト照合とそれ以外のロケール情報を区別します。

### シートの書式の既定値

`fm_sheet_format_defaults_t` のフィールドは、次の順に並びます。

- `default_column_width_chars`
- `default_row_height_pt`
- `base_column_width_chars`
- `has_default_column_width_chars`
- `has_default_row_height_pt`
- `custom_height`
- `zero_height`
- `effective_default_column_width_chars`
- `effective_default_row_height_pt`
- `effective_visible_row_height_pt`

列幅は、`<col width>` が持つのと同じ、列のパディングを含む保存幅で、高さはポイント単位です。

`fm_sheet_get_format_defaults()` は、保存された既定値、または `base_column_width_chars` と標準フォントから導出した値から effective フィールドを埋めます（Calibri 11・基準幅 8 の保存幅は `9.140625` で、表示は 8.43 です）。既定の行の高さを持たないシートの `effective_default_row_height_pt` は、プロファイルのホストでの Normal フォントの行の高さで、Windows のプロファイルの Calibri 11 なら 15 ポイントです。そのシートの印刷レイアウトは引き続き `102/7` ポイントを使います。詳しくは、`custom_height` のない既定値についての Mac プロファイルの規則とあわせて [表示とジオメトリ](/ja/workbook/presentation#sheet-defaults) を参照してください。`effective_visible_row_height_pt` は高さを持たない行が表示されたときの高さで、`effective_default_row_height_pt` と異なるのは行が既定で非表示のシートだけです。

`fm_sheet_update_format_defaults()` は `fm_sheet_format_defaults_patch_t` を受け取り（`default_column_width_chars`、`default_row_height_pt`、`base_column_width_chars`、`custom_height`、`zero_height` のそれぞれに `_op` メンバーがあります）、負数・NaN・無限大の既定値を拒否します。`default_row_height_pt` を設定すると `custom_height` も設定され、削除すると `custom_height` も解除されます。ただし同じパッチで `custom_height` を指定すればそちらが優先されます。effective フィールドは出力専用です。

### ロケールとテキスト

関数メタデータは構造情報で、ロケールに依存しません。Excel の表示名を必要とするホストは、プロファイル単位の関数を使います。

```c
/* ステータスの確認は省略しています。 */
const char* localized = NULL;
const char* canonical = NULL;
const char* shown = NULL;
const char* stored = NULL;
char shown_copy[256];
fm_locale_facts_info_t facts = FM_STRUCT_INIT(fm_locale_facts_info_t);

fm_localize_function_name("SUM", "mac-365-de_DE", &localized);        /* "SUMME" */
fm_canonicalize_function_name(localized, "mac-365-de_DE", &canonical); /* "SUM" */
fm_localize_formula("=SUM(1.5,TRUE)", "mac-365-de_DE", NULL, &shown);
/* 次の呼び出しは shown が指すスレッドローカルバッファを再利用します。 */
snprintf(shown_copy, sizeof shown_copy, "%s", shown);
fm_canonicalize_formula(shown_copy, "mac-365-de_DE", NULL, &stored);
fm_get_locale_facts("mac-365-de_DE", &facts);
```

5 つの関数は数値のロケールコードではなくプロファイル ID を受け取ります。数式の 2 関数は `fm_reference_notation_spec_t` を受け取り（`NULL` なら A1 のまま）、その `r1c1`、`has_base`、`base_row`、`base_col` で参照をプロファイルの R1C1 形式で書きます。`fm_workbook_parse_reference()` も同じレコードで参照の文字列を読みます。

`fm_locale_facts_info_t` は区切り文字、真偽値名、日付順、通貨、`measured`、テキスト照合の実測値かを示す `collation_measured` を返します。テキスト照合の実測値を持つのは `mac-*` プロファイルだけです。

`fm_compare_text(a, b, strength, profile_id, &order)` は、`FM_COLLATION_STRENGTH_COMPARE`、`FM_COLLATION_STRENGTH_DYNAMIC`、`FM_COLLATION_STRENGTH_CLASSIC_EXACT` のいずれかの規則で 2 つの UTF-8 テキストを比較し、`-1`、`0`、`1` を書き込みます。

`fm_get_collation_classes(values, count, strength, profile_id, class_ids, &class_count)` は `fm_value_t` ごとに密なクラス ID を書き込みます。ID は SORT の順序で昇順に振られ、その呼び出しの中だけで意味を持ちます。どちらも JavaScript や Python と同じく、強度をプロファイル ID より前に取ります。比較規則とクラスの規則は [テキスト照合](/ja/compatibility/text-collation) を参照してください。

### 数式の設定

`fm_sheet_set_formula()` はセルを変更する前に数式全体を検証します。不正な数式はパーサーのステータス（[数式の構文エラー](#parse-errors) を参照）を返し、既存の数式とキャッシュ状態を変更しません。XLSX または XLSB に保存済みの不正な数式は、保存されたテキストのまま読み込めます。再計算後はワークブックの読み込み失敗ではなく、セルの `#NAME?` エラー値として現れます。

### 名前付きスタイル

名前付きスタイルは、`name`、`style_xf_index`、`has_builtin_id`、`builtin_id`、`outline_level`、`hidden`、`custom_builtin` を持つ `fm_cell_style_t` で表します。`fm_workbook_get_cell_style_at()`、または名前を指定する `fm_workbook_get_cell_style()` で読み取り、`fm_workbook_set_cell_style()` で追加または置換します。

| フィールド | 意味 |
| --- | --- |
| `style_xf_index` | 名前付きスタイルの `cellStyleXfs` テーブルを指します。 |
| `builtin_id` | `0..53`。`has_builtin_id` が設定されているときだけ読み、設定されていなければカスタムスタイルです。 |
| `outline_level` | 組み込みの `RowLevel_n` / `ColLevel_n` スタイルで `0..6`、それ以外では `0` です。 |
| `name` | 読み取り結果の `name` はワークブックが所有し、setter は入力文字列をコピーします。 |

### セルの XF インデックスとスナップショット

行と列のスタイル（`fm_sheet_set_column_xf_index()`、`fm_sheet_set_row_xf_index()` と対応する `reset` 関数）、`fm_sheet_reset_cell_xf_index()`、`fm_sheet_get_range_xf_bases()` / `fm_sheet_get_range_xf_bases_excluding()` → `fm_sheet_remap_range_xfs()` による変更と、その取り消しに使う `fm_sheet_snapshot_range_xfs()` / `fm_sheet_restore_range_xfs()` は [書式とワークブック設定](/ja/workbook/styles) の規則に従います。

`fm_sheet_get_cell_xf_indices()` は、`range` の中でセルの XF が 0 以外の格納済みセルを行優先の順に `fm_xf_cell_t` で列挙します。使用範囲の外にある書式だけのセルも含み、`capacity == 0` で呼ぶと件数だけが返ります。`range` は必須で、`NULL` は `FM_STATUS_BINDING_NULL_POINTER` になるため、格納済みのセルをすべて列挙するにはグリッド全体を渡します。セル数の上限はないので、大きな矩形に書式を付けたシートは範囲ごとに読んでください。

`fm_sheet_get_show_phonetic_cells()` は、同じ方法、同じ必須の `range` で「ふりがなの表示」フラグが立っているセル（`fm_sheet_get_cell_show_phonetic()` が読むフラグ）を列挙します。フラグだけを持つ空白セルも含みます。

空白セルが格納されるのは、自分の書式（既定以外の書式か、行・列の書式を上書きする明示的な既定の書式）を持つ間だけです。`fm_sheet_get_cell_count()` が数え `fm_sheet_get_cell_at()` が列挙するのは、そうしたセルと内容を持つセルで、書式だけの座標は数式が `NULL` の空白値として返ります。

スナップショットは不透明なバイト列で、`fm_buffer_destroy()` で解放します。

`fm_sheet_update_cell_format()` は、`fm_cell_format_patch_t` を選択範囲に適用します。値のフィールドごとに保持・設定・消去の操作を持ち、フォント、塗りつぶし、罫線、配置、保護のグループにはそれぞれのパッチ構造体があります。書き込みの前にパッチ全体を検査するため、失敗しても何も変わりません。フォントの規則は [書式とワークブック設定](/ja/workbook/styles) の `updateCellFormat` と同じです。

テーマのスクリプト別フォント（`fm_workbook_get_theme_script_font_count()` / `_at()`、`fm_workbook_set_theme_script_font()`）は [表示とレイアウト](/ja/workbook/presentation) を参照してください。

## 関数群

ポインターを返す宣言には、その寿命を `Lifetime:` として `formulon_c.h` に記載しています。次の一覧は `src/c_api/formulon_c.h` のすべての `FM_API` 宣言から生成したものです。説明列は宣言に付いた Doxygen コメントの最初の 1 文で、API 自身の英語のテキストをそのまま載せています。1 つのコメントの下にまとめて宣言された関数は、その説明を共有します。

各節の関数の表の下にある 2 つ目の表は、その節に属する型の一覧です。構造体、列挙型、不透明ハンドル、typedef、コールバック、公開の `FM_` マクロを載せています。行を開くと、構造体のフィールドがその上か横のコメントとともに表示され、列挙型なら定数とその値が表示されます。`formulon_status.h` の `FM_STATUS_*` コードは、[エラーの型](#error-types) にある `fm_status_t` の値として載せています。どの節にも属さない型は [共通の型](#common-types) にあります。

::: info 参照元
この一覧は、ドキュメント対象 {{ reference.version }} のコアソースから生成しています。<a :href="`https://github.com/libraz/formulon/commit/${reference.source.commit}`">取得元のコミット</a>を固定し、WASM・Python・C の宣言を同じリビジョンで照合しています。デモは公開済みパッケージを使い、実行バージョンを別に表示します。
:::

### ライブラリ、診断、ログ {#library}

<ApiReferenceTable surface="c" family="library" />

<ApiReferenceTable surface="c" family="library" kind="types" />

### ワークブックのライフサイクルと入出力 {#lifecycle}

<ApiReferenceTable surface="c" family="lifecycle" />

<ApiReferenceTable surface="c" family="lifecycle" kind="types" />

### シートと構造 {#sheets}

<ApiReferenceTable surface="c" family="sheets" />

<ApiReferenceTable surface="c" family="sheets" kind="types" />

### セル {#cells}

<ApiReferenceTable surface="c" family="cells" />

<ApiReferenceTable surface="c" family="cells" kind="types" />

### 再計算 {#calculation}

<ApiReferenceTable surface="c" family="calculation" />

<ApiReferenceTable surface="c" family="calculation" kind="types" />

### ホスト関数 {#host-functions}

<ApiReferenceTable surface="c" family="host-functions" />

<ApiReferenceTable surface="c" family="host-functions" kind="types" />

### 読み取り専用の評価 {#evaluation}

<ApiReferenceTable surface="c" family="evaluation" />

### プロファイル、ロケール、テキスト {#profiles}

<ApiReferenceTable surface="c" family="profiles" />

<ApiReferenceTable surface="c" family="profiles" kind="types" />

### 定義名 {#names}

<ApiReferenceTable surface="c" family="names" />

<ApiReferenceTable surface="c" family="names" kind="types" />

### テーブル {#tables}

<ApiReferenceTable surface="c" family="tables" />

<ApiReferenceTable surface="c" family="tables" kind="types" />

### 依存関係、スピル、外部リンク {#dependencies}

<ApiReferenceTable surface="c" family="dependencies" />

<ApiReferenceTable surface="c" family="dependencies" kind="types" />

### シートの表示と保護 {#view}

<ApiReferenceTable surface="c" family="view" />

<ApiReferenceTable surface="c" family="view" kind="types" />

### 行、列、ジオメトリ {#rows-columns}

行と列のセッターは、`sheet_index` の後に 0 始まりで両端を含む範囲 `first, last` を取ります。`fm_sheet_set_column_width(wb, sheet_index, first, last, width_chars)` や `fm_sheet_set_row_outline` がその例です。行と列の挿入、削除も同じ範囲を取ります。`last < first`、または `last` が最終列（16383）や最終行（1048575）を超えると `FM_STATUS_INVALID_ARGUMENT` を返し、拒否された呼び出しはレイアウトを変えません。`fm_sheet_set_column_width` は既存の上書きに幅をマージします。重なる列では新しい幅が優先され、以前のエントリーの重ならない部分は残ります。

<ApiReferenceTable surface="c" family="rows-columns" />

<ApiReferenceTable surface="c" family="rows-columns" kind="types" />

### 表示テキスト {#display}

<ApiReferenceTable surface="c" family="display" />

<ApiReferenceTable surface="c" family="display" kind="types" />

### スタイル {#styles}

<ApiReferenceTable surface="c" family="styles" />

<ApiReferenceTable surface="c" family="styles" kind="types" />

### テーマと色 {#themes}

<ApiReferenceTable surface="c" family="themes" />

<ApiReferenceTable surface="c" family="themes" kind="types" />

### セルの結合 {#merges}

<ApiReferenceTable surface="c" family="merges" />

### コメントとハイパーリンク {#comments-links}

<ApiReferenceTable surface="c" family="comments-links" />

<ApiReferenceTable surface="c" family="comments-links" kind="types" />

### スレッド形式のコメントと人物 {#threaded-comments}

<ApiReferenceTable surface="c" family="threaded-comments" />

<ApiReferenceTable surface="c" family="threaded-comments" kind="types" />

### オートフィルター {#filters}

<ApiReferenceTable surface="c" family="filters" />

<ApiReferenceTable surface="c" family="filters" kind="types" />

### データの入力規則 {#validation}

<ApiReferenceTable surface="c" family="validation" />

<ApiReferenceTable surface="c" family="validation" kind="types" />

### 条件付き書式 {#conditional-formats}

<ApiReferenceTable surface="c" family="conditional-formats" />

<ApiReferenceTable surface="c" family="conditional-formats" kind="types" />

### 画像と描画オブジェクト {#images}

<ApiReferenceTable surface="c" family="images" />

<ApiReferenceTable surface="c" family="images" kind="types" />

### グラフ {#charts}

<ApiReferenceTable surface="c" family="charts" />

<ApiReferenceTable surface="c" family="charts" kind="types" />

### 印刷設定とページ分割 {#print}

<ApiReferenceTable surface="c" family="print" />

<ApiReferenceTable surface="c" family="print" kind="types" />

### ピボットテーブル {#pivots}

<ApiReferenceTable surface="c" family="pivots" />

<ApiReferenceTable surface="c" family="pivots" kind="types" />

### ピボットキャッシュ {#pivot-caches}

<ApiReferenceTable surface="c" family="pivot-caches" />

<ApiReferenceTable surface="c" family="pivot-caches" kind="types" />

### エラーの型 {#error-types}

ステータスコード、エラークラス、構文エラーの位置、セルエラーの序数です。各ステータスの意味は [エラーモデル](/ja/compatibility/errors) にあります。

<ApiReferenceTable surface="c" family="errors" kind="types" />

### 共通の型 {#common-types}

複数の節で使う型です。値、セルのアドレスと矩形、シートの参照などがあります。

<ApiReferenceTable surface="c" family="common-types" kind="types" />

## 次に読むもの

- [シート・セル・構造](/ja/workbook/operations) ─ 座標モデルと編集
- [書式とワークブック設定](/ja/workbook/styles) ─ 書式、ワークブックの設定と保護
- [名前・結合・ハイパーリンク・アウトライン](/ja/workbook/names-links) ─ 定義名とシートごとのその他の構造
- [表示とレイアウト](/ja/workbook/presentation) ─ 表示文字列、テーマ、スタイル、寸法、ページ分割
- [テーブルと AutoFilter](/ja/workbook/tables-autofilter) ─ テーブルハンドル、列、スタイル、AutoFilter の範囲
- [フィルターと入力規則](/ja/workbook/filters-validation) ─ AutoFilter と候補値の検証
- [コメントとメモ](/ja/workbook/comments) ─ スレッドコメント、人物、メモ
- [画像と描画](/ja/workbook/images) ─ 描画オブジェクト、画像のアンカー、セル内の画像
- [図形](/ja/workbook/shapes) ─ 図形、テキストボックス、コネクタ
- [スライサー](/ja/workbook/slicers) ─ テーブルスライサー
- [スパークライン](/ja/workbook/sparklines) ─ スパークライングループ
- [再計算](/ja/workbook/recalculation) ─ 変更されたセル、反復計算、時計に依存する関数
- [ファイル形式](/ja/workbook/file-formats) ─ XLSX / XLSB の選択と保持境界
- [ソースからビルド](/ja/development/build-from-source) ─ ネイティブライブラリとツールのビルド
