---
description: 'XLSB ライターがモデルから書き出すもの、保存されていたとおりに保つもの、省いて報告するもの、保存を失敗させるものを、機能ごとの表と saveWithDiagnostics のカウンターで説明します。'
---

# XLSB {#xlsb}

XLSB は Excel のバイナリ形式のワークブックです。このページでは、`.xlsb` への保存でモデルから書き出す内容、保存されていたとおりに保つ内容、省く内容、保存を拒否する内容を一覧にします。

<DiagramLayers :layers="[
  { title: 'モデル', nodes: [{ label: 'ワークブックモデル', note: 'XLSX ライターが書き出せる内容' }] },
  { title: 'XLSB ライター', nodes: [{ label: 'saveWithDiagnostics(WorkbookFormat.Xlsb)', note: 'モデルを 1 回走査' }] },
  { title: '結果', nodes: [
      { label: 'モデル化して書き出す', note: 'モデルから書き出し' },
      { label: 'そのまま保持', note: 'モデル化していないパーツと関係', tone: 'alt' },
      { label: '省いて報告', note: 'deferredFeatureCount に計上' },
      { label: '保存が失敗', note: 'StatusCode.IoFeatureNotWritable', tone: 'alt' }
    ] }
]" label="ワークブックモデルは XLSB ライターを通り、各機能は 4 つの結果のいずれかになる。モデル化して書き出す、そのまま保持する、省いて deferredFeatureCount で報告する、IoFeatureNotWritable で保存が失敗する" caption="deferredFeatureCount が 0 でなければ、XLSB はモデルと異なります。ライターがまったく書き出せない機能があると、保存は失敗します。" />

XLSB は XLSX と同じワークブックモデルを使いますが、モデルが持つ内容をすべて書き出せるわけではありません。何が省かれたかは、診断付きで保存すると確認できます。

::: code-group

```js run [JavaScript]
import createFormulon, { WorkbookFormat } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValue('A1', 42)
console.log(wb.saveWithDiagnostics(WorkbookFormat.Xlsb).deferredFeatureCount) // 0

// A custom style usable by neither tables nor PivotTables: the XLSB writer leaves it out.
wb.setTableStyle({ name: 'Ledger', table: false, pivot: false })
const out = wb.saveWithDiagnostics(WorkbookFormat.Xlsb)
console.log(out.deferredFeatureCount, out.downgradedFormulaCount) // 1 0
```

```python run [Python]
from formulon import TableStyle, Workbook, WorkbookFormat

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 42
    print(wb.save_with_diagnostics(format=WorkbookFormat.XLSB).deferred_feature_count)  # 0

    # A custom style usable by neither tables nor PivotTables: the XLSB writer leaves it out.
    wb.set_table_style(TableStyle(name="Ledger", table=False, pivot=False))
    out = wb.save_with_diagnostics(format=WorkbookFormat.XLSB)
    print(out.deferred_feature_count, out.downgraded_formula_count)  # 1 0
```

:::

`deferredFeatureCount` は、XLSB ライターが出力しなかった機能の件数です。どのプロファイルでも、新しいワークブックは 0 件で保存できます。

XLSX への保存でもこの件数を数えます。対象は次のとおりです。

- XLSB 由来でリーダーが読み取れなかったピボットテーブル。
- XLSB 由来で XLSX の形を持たないユーザー設定のビュー。
- XLSB 由来のマクロ名（マクロシートのないワークブックは XLSX にマクロ名を持てないため、Excel と同じく書き出しません）。
- XLSB のシートの印刷レコードのうちモデルで正確に表せないもの。印刷レコードは、印刷オプション、余白、ページ設定、ヘッダー / フッター、行の改ページ、列の改ページの種類ごとに数えます。

どちらの形式でも、保存されていたとおりに保ったリッチ値は、ワークブック内のリッチエラーを通常のエラーとして保存するときか、そのメタデータパーツを書き出さないときに 1 回数えます。また、図形のプリセットが定義していない調整ハンドルと、同じ名前が繰り返された調整ハンドルは、Excel がそれを含むファイルを開かないため保存時に省き、1 つずつ数えます。調整ハンドルを定義しないプリセットの調整ハンドルは、Excel と同じく数えずに省きます。

`downgradedFormulaCount` は、XLSB のトークン形式で表せずキャッシュ済みのリテラルとして書き出した数式の件数です。

XLSB から読み込んだワークシートのレコードのうち、モデルが持たないもの（テーブルへの参照、モデルで正確に表せない印刷レコードなど）と、モデルに取り込めない描画は、リレーションシップとともにバイト列のまま保持します。XLSB から読み込んだ AutoFilter はモデルに取り込むので、型付き API から扱えます。モデルからそのまま書き戻せない AutoFilter は、保存されていたとおりに保持します。

XLSB から読み込んだピボットテーブルとそのキャッシュは、XLSX と同じくモデルに取り込みます。そのため、内容を確認し、編集し、更新でき、XLSX に保存しても残ります。リーダーが読み取れないピボットテーブルは、保存されていたとおりに保持します。機能ごとの現在の挙動は下の表のとおりです。

| XLSB の機能 | 現在の挙動 |
| --- | --- |
| スタイル（`BrtFmt` / `BrtXF`）と差分書式（`BrtDXF`） | モデル化して出力。読み込み時に `BrtDXF` をデコードするため、条件付き書式のルールは解決できる `dxfIndex` を保ち、`.xlsb` から `.xlsx` に変換しても書式が残ります。編集していないスタイルテーブルはバイト単位でそのまま書き出し、`addDxf()` などでスタイルを編集した後は、モデルからスタイルパートを再生成します。名前付きセルスタイルは `.xlsb` から読み込まれ、`.xlsb` や `.xlsx` で保存しても名前を保ちます |
| 行 / 列レイアウト、結合 | モデル化して出力 |
| ワークブックのプロパティ（`date1904` を含む `BrtWbProp`）と計算設定（`BrtCalcProp`） | モデル化して出力。手動計算や反復計算の設定も保存後に残ります。Excel 自身が `.xlsb` 保存で落とす設定（`workbookPr dateCompatibility` と `allowRefreshQuery`、別の名前空間の属性、ウィンドウの拡張リスト、ワークブックが使わないメタデータ型）は報告せずに省略し、名前空間のない未知の属性は報告します |
| シートビュー、表示倍率、ウィンドウ枠の固定と分割、選択範囲 | モデル化して出力。ウィンドウ枠、選択範囲、すべてのブックビュー、追加ウィンドウのシートビューも対象（[詳細](#xlsb-sheet-views)） |
| ユーザー設定のビュー（[表示] > [ユーザー設定のビュー]） | XLSB の再保存でも、`.xlsx` と `.xlsb` の間でどちらの方向に保存しても保持（[詳細](#xlsb-custom-views)） |
| グラデーション塗りつぶし、差分書式のフォントの輪郭 / 影 / 狭く / 広く | モデル化して出力（`BrtFill`、`BrtDXF`） |
| 動的配列メタデータと対応するトークン化数式 | モデル化して出力 |
| ピボットキャッシュとピボットテーブル | 読み込み時にモデルに取り込む。リーダーが読み取れないものは保存されていたとおりに保持（[詳細](#xlsb-pivot-tables)） |
| 条件付き書式 | モデル化して出力。対応する判定式を評価し、x14 データバーや独自アイコンセット（`BrtCFIcon`）の表示情報も扱う。数式のしきい値も書き出す。しきい値の数式が別のブックの定義名を参照していると、保存は `StatusCode.InvalidArgument` で失敗する。Excel が x14 ルールの横に追加する従来形式のコピーは、1 つのルールとして読み込まれる |
| 入力規則 | モデル化して出力。入力モード（IME）も含む。入力候補と保存済みセルを明示的に確認できるが、自動的な値の変更や強制は行わない |
| シナリオ、ウォッチ式、無視したエラー | 保存を通して保持し、`.xlsx` と `.xlsb` の間でどちらの方向にも変換する。レコードで表せない設定を持つ `.xlsx` の要素は、`.xlsb` への保存では書き出さない |
| シート / ワークブック保護 | メタデータとしてモデル化して出力。`lockWindows`、`lockRevision`、リビジョンパスワード（`BrtBookProtection`、`BrtBookProtectionIso`）と保護された範囲（`BrtRangeProtection`）を含む。セルロックはエンジンで強制しない（[詳細](#xlsb-protection)） |
| AutoFilter と並べ替えの状態 | シートごとにモデル化して出力し、読み込み時にモデルへ取り込む。シートのフィルターモードは条件に従う（[詳細](#xlsb-autofilter)） |
| ハイパーリンク | ワークブックモデルからモデル化して出力 |
| 図形 / テーブル参照、リレーションシップ | モデル化していないものはバイト列のまま保持。互換性のある保持済み末尾はそのまま出力する場合がある |
| 従来型ノートとその描画、スレッドコメント、人物 | シートごとにモデル化して出力し、読み込み時にモデルへ取り込む。ノートの書式付きの run はフォントを保つ。リビジョン ID のないノートには、Excel が割り当てるのと同じ ID を付ける。ID は、シートのタブ位置と、そのシートのノートの中での順番から決まる。API で作ったノートはリビジョン ID を持たず、読み込んだノートを編集した場合は ID を保つ |
| OOXML の描画（画像・グラフ・図形） | シートのリレーションシップと描画レコードを付けて出力。スライサーのフレーム、SmartArt などグラフ以外のグラフィックフレームを含む描画は関連付けず、シートごとに 1 件として報告。XLSB から読み込んだ描画は XLSX の描画と同じく編集でき、取り込めないものはバイト列のまま保持して出力 |
| 印刷オプション、余白、ページ設定、ヘッダー / フッター、手動改ページ | `.xlsx` から読み込んだワークブックや API で作ったワークブックでは、モデルから出力（[詳細](#xlsb-print-settings)） |
| テーブルと構造化参照 | モデル化して出力（スタイル・フラグ・集計行・計算列・AutoFilter・並べ替え状態を持つ `BrtBeginList`、`PtgList`）。レコードで保持できないテーブルの設定は報告 |
| What-If データテーブル | 起点セルの値レコードの前に `BrtTable` として、常に計算するフラグ付きで出力 |
| スパークライングループ | XLSX と同様に列挙・編集でき、書き出される。`.xlsx` から読んだデータ範囲や日付の範囲が和集合、構造化参照、式のいずれかなら、保存は `StatusCode.IoFeatureNotWritable` で失敗する |
| テーブルスライサー | XLSB の再保存でも保持。XLSX 由来のものは書き出さず、報告 |
| ユーザー定義のテーブル / ピボットテーブルスタイル、既定のスタイル名 | 要素が使う差分書式とともにモデル化して出力し、読み込み時にも読み取る。テーブルとピボットテーブルのどちらでも使えないスタイルは省略して報告 |
| 表現できないシート既定値 | Excel が持てない既定の列幅、基準の幅、行の高さは形式の既定値で書き出して報告。8 以上のアウトラインレベルは `.xlsx` と同じく 7 として書き出す |
| 非対応数式 | キャッシュ済みリテラルへ置き換える場合があり、件数を報告。アドイン関数、[ホスト関数](/ja/tasks/host-functions)など組み込み ID を持たない関数の呼び出しは数式として書き出す。引数が 254 個を超える呼び出しはキャッシュされた値として書き出す。`=Nope!A1` や `=SUM(Data:Nope!A1)` のように、シート修飾がブックにないシートを指す数式は、キャッシュされた値だけを書き出す。`.xlsx` への保存では数式の文字列を保つ |

保存後の `deferredFeatureCount` が 0 でなければ、XLSB の内容はモデルと異なります。XLSB ライターがまったく書けない機能があると、保存全体が失敗します。`save` と `saveWithDiagnostics`（Python は `save` と `save_with_diagnostics` で、`IoError` として送出）は `StatusCode.IoFeatureNotWritable` を投げ、何も書き込みません。エラーの `context` の `kind=` が機能を、シート単位の機能では `sheet_index=` がシートを示します。

CLI の `recalc -o` で `.xlsb` のパスを指定した場合も、同じ状況では終了ステータス 1 で終わります。どちらのコンテナも、シート ID をシートの位置で振り直さず、元のファイルのものを保持します。

印刷範囲と印刷タイトルは定義名として XLSB に出力されます。ワークシート末尾の保持からピボットの保存を推測しないでください。これらが重要な場合は、入力ファイルを保持したうえで出力パッケージを確認してください。

## 機能ごとの詳細 {#feature-details}

### シートビュー {#xlsb-sheet-views}

- ウィンドウ枠は列の分割を先にした `BrtPane`、選択範囲はウィンドウ枠ごとに 1 つの `BrtSel` として書き出し、すべてのブックビュー（`BrtBookView`）と追加ウィンドウのシートビューも対象です。
- ビューの拡張リストは Excel と同じく書き出しません。
- ブックにないウィンドウのビューは、保存されていたウィンドウ ID のまま読み書きします。
- 最初のウィンドウでメインのビューと並ぶ 2 つ目のビューは書き出さずに報告します。
- 未知の表示モードのビューは標準として書き出して報告し、読み込み時も標準として読みます。

### ユーザー設定のビュー {#xlsb-custom-views}

- ユーザー設定のビューは XLSB の再保存でも保持します。`.xlsx` から `.xlsb`、`.xlsb` から `.xlsx` への保存でも、ブックのビューごとに、各シートのビューと合わせて Excel と同じ形で書き出します。
- シートのユーザー設定のビューが持つ余白、印刷オプション、ヘッダー / フッター、改ページ、フィルターはビューに属したままで、シート自身の設定としては読みません。
- 保存先の形式が保持できないビューは、そのシートのビューと合わせて省略します。省略するのは、保存先の形式で正確に表せない AutoFilter を持つビューと、`.xlsb` から `.xlsx` へ保存するときの自動改ページを持つビューです。
- どちらの形式への保存でも、省略したビューを `deferredFeatureCount` で報告します。`.xlsb` への保存では、保存するどのシートにも残っていないブックのビューも報告します。

### ピボットキャッシュとピボットテーブル {#xlsb-pivot-tables}

- どちらも読み込み時にモデルに取り込みます。リーダーが読み取れないものは保存されていたとおりに保持し、XLSB への保存では残し、XLSX への保存では書き出さずに報告します。
- 保存では、XLSB から読み込んで変更のないピボットテーブルは Excel が保存したとおりに、XLSX から読み込んだもの、API で作ったもの、編集・更新をしたものはモデルから、ワークブックのプロファイルに合わせた Windows か Mac の Excel のレコードで書き出します。
- 空白のソースセルは、キャッシュフィールドが共有アイテムを持つかどうかにかかわらず、Excel と同じ形で書き出します。
- ピボットグラフなど、エンジンがまだ XLSB に書き出さない機能を持つピボットテーブル（[一覧](/ja/compatibility/file-format-support#preservation-rule)）は、そのキャッシュと、同じキャッシュを使うほかのピボットテーブルとともに書き出さず、報告します。保存のほかの部分は成功します。

### シート / ワークブック保護 {#xlsb-protection}

- `.xlsb` から読んだセキュリティ記述子は読んだとおりに書き戻します。
- 8,191 を超える矩形を持つ範囲は読み込んだファイルにだけ現れ、Excel と同じく `BrtRangeProtection14` レコードとして読み書きします。
- Excel が符号化できるセキュリティ記述子はレコードに保存します。
- それ以外のセキュリティ記述子のテキスト、1 から 255 の UTF-16 単位に収まらない名前、解析できない範囲、8,191 を超える矩形と新しい形式のパスワードハッシュの組み合わせ（このレコードはハッシュを持てません）のいずれかを持つ範囲があると、保存は `StatusCode.IoFeatureNotWritable` で失敗し、エラーの文脈は `kind=protected_range_descriptor`、`kind=protected_range_title`、`kind=protected_range_sqref`、`kind=protected_range_rects` のいずれかを示します。
- デコードできない保護範囲のレコードは読み込みで飛ばし、`skippedFeatureCount` に数えます。

### AutoFilter と並べ替えの状態 {#xlsb-autofilter}

- Excel が作成した日付フィルターに付けるリッチデータ形式の日付グループ条件と、Excel が最後にフィルターを適用したときに計算した境界を持たないトップテンまたは動的な条件は省略して報告します。
- 書式のない色の条件は、Excel と同じく報告せずに省略します。
- 値フィルターはどのカレンダー種別でも値を保ち、空白のカスタム条件（`equal ""`）は読み込みと保存を通して残ります。
- モデルからそのまま書き戻せない読み込み済みのフィルターは、保存されていたとおりに保持します。

### 印刷設定 {#xlsb-print-settings}

- ページ設定は用紙サイズ、拡大縮小、解像度、部数、先頭ページ番号、ページの順序、印刷の向き、白黒、簡易印刷、コメントとエラーの印刷を保ち、自動改ページは Excel と同じく書き出しません。
- シートのプロパティのレコードは、ページに合わせて印刷する設定とアウトラインの設定を持ちます。そのほかの `<sheetPr>` の設定とプリンター設定のパーツは報告します。
- XLSB から読み込んだページ設定と余白は、XLSX 版と同じ内容としてモデルに取り込むので、`getPageSetup()` と `getPageMargins()` で読め、`.xlsx` に保存しても残ります。ユーザー設定のビューの余白と印刷オプションは、そのビューに属したままです。プリンター設定を参照するページ設定や、Formulon が読まない設定を含むページ設定はバイト列のまま保持し、API からは既定値が返ります。
- XLSB から読み込んだヘッダー / フッターと手動改ページも同じくモデルに取り込むので、`getHeaderFooter()` と `listRowBreaks()` から見え、`.xlsx` に保存しても残ります。モデルからそのとおりに書き戻せないものはバイト列のまま保持します。
- XLSB から読み込んだ印刷オプションは、保存されていたレコードをライターがそのとおりに書き戻せる場合にモデルに取り込むので、`getPrintOptions()` で読め、`.xlsx` に保存しても枠線と見出しの設定が Excel の記述どおりに残ります。それ以外はバイト列のまま保持します。
- `.xlsx` への保存では、これらのレコードの種類のうちモデルで正確に表せないものを種類ごとに `deferredFeatureCount` に数えます。すべて既定値の印刷オプションは数えません。`.xlsb` への保存ではどの種類も保持します。
