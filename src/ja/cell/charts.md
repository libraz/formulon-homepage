---
title: グラフ | formulon-cell
description: formulon-cell でワークブックのグラフを作成、確認、編集します。
---

# グラフ {#charts}

formulon-cell はグラフのデータ参照をワークブックと一緒に保存し、対応する 2D グラフを描画します。グラフを保存すると、設定もワークブックに残ります。

| 種類 | 用途の例 |
| --- | --- |
| 縦棒・横棒 | 項目ごとの値を比べる |
| 折れ線・面 | 値の並びや傾向を見る |
| 円・ドーナツ | 1 つの合計に対する内訳を見る |
| 散布図 | 数値の X と Y の組を比べる |

## グラフを操作する

デモを開き、サンプルワークブックの `A1:C9` を選択して、挿入リボンからグラフを選びます。この範囲には項目列と 2 つの数値系列が含まれます。グラフは再計算後にセルの値を読み直します。グラフのヘッダーから「要素」「スタイル」「フィルター」を確認できます。

<ClientOnly>
  <CellFullDemo />
</ClientOnly>

デモは表計算 UI をオーバーレイで開きます。データの配置やホスト API は、このガイドの続きを参照してください。

UI では縦棒、横棒、折れ線、面、円、ドーナツ、散布図を作成できます。参照元のセルを再計算すると、グラフにも新しい値が反映されます。「要素」から既存グラフの種類を変えられます。「おすすめグラフ」は選択範囲の形状から種類を選びます。グラフの移動、サイズ変更、削除は元に戻す操作とやり直しに対応します。

グラフはブックに保存されます。読み込んだ XLSX ファイルのグラフは表示・編集でき、UI で作成・編集したグラフもブックと一緒に保存されます。グラフの作成時に省略した設定には、Excel のグラフテンプレートが書き込む値を使います。`title` を省略すると Excel の自動タイトルになり、`''` を指定するとタイトルを表示しません。UI では、シートが保護されている場合や操作ポリシーが拒否する場合、グラフの編集は拒否されます。

このモジュールで描画できないグラフは、タイトルを示すプレースホルダーとして表示します。対象は 3D、バブル、レーダー、株価、等高線、補助円グラフ付き円グラフ、複数のプロットを持つ複合グラフ、ウォーターフォールやヒストグラムなどの新しいグラフの種類です。プレースホルダーは移動、サイズ変更、削除ができますが、設定は編集できません。ピボットグラフの系列とデータ範囲はピボットテーブルに従うため、系列の方向、系列の一覧、フィルターは変更できません。

## ホストからグラフを操作する

ホストのコードでは、グラフは `Sheet` ファサードの `Chart` ハンドルです。例では、マウント済みの `SpreadsheetInstance` を `instance` とし、最初のシートの `A1:C9` に元データがあるものとします。ファサードからの書き込みはインスタンスの元に戻す履歴に入り、グリッドはグラフを再描画します。

```ts
import { ChartAxisKind, ChartBarDirection, ChartPlotType } from '@libraz/formulon'

const sheet = instance.workbook.sheet(0)
const chart = sheet.addChart({
  type: ChartPlotType.Bar,
  barDirection: ChartBarDirection.Column,
  range: 'A1:C9',
  title: 'Sales and costs',
})
chart.updateAxis({ kind: ChartAxisKind.Value }, { min: 0, majorUnit: 20 })
```

`sheet.addChart(input)` は範囲からグラフを作って返し、`sheet.listCharts()` はシートのグラフを一覧し、`sheet.chart(id)` は 1 つを取得します。`Chart` のメンバーはエンジンの `Chart` の同名メンバーです。読み取りには `getProperties()` と `getData()`、編集には `setType`、`setSource`、`setTitle`、`setLegend`、`setFilter`、`addSeries`、`updateSeries`、`removeSeries`、`setPoint`、`updateAxis`、`updateDisplay`、`updatePlot` を使います。編集に失敗すると `FormulonError` を送出します。ファサードからの書き込みはホストのコードなので、操作ポリシーとシートの保護は適用されません。作成時のオプションと各編集メソッドは [ワークブックのグラフモデル](/ja/workbook/charts) で説明しています。

### 種類変更とドーナツグラフ

種類や系列の方向を変えると、その下書きに合わせて系列・点・フィルターの選択欄を更新します。「適用」は種類と設定をまとめて履歴 1 件に記録し、「キャンセル」はグラフを変更しません。円グラフの軸や縦棒グラフの穴サイズのように、選んだ種類で使わない設定はブック内のグラフに残りません。配色や凡例の暗黙の既定値は種類に合わせて変わり、明示的な設定として固定されません。

ドーナツは表示する系列ごとに同心円のリングを描き、最初の系列を内側に配置します。各リングの扇形と割合ラベルには、その系列の合計を使います。系列フィルターはリングを、項目フィルターは全リングの該当する扇形を非表示にします。`holeSize` は 10〜90% で、このモジュールの既定値は 50 です。`firstSliceAngle` は全リングをまとめて回転します。扇形が 1 つのリングでも中央の穴は透明です。ドーナツのラベルは各扇形のリング幅の中央に自動配置します。円とドーナツには軸がありません。ラベルは重なりを減らす位置に自動配置しますが、内側のリングが小さい場合や文字が大きい場合は重なることがあります。グラフを広げるか、ラベルの文字サイズを小さくしてください。

```ts
import type { ChartSpec } from '@libraz/formulon-cell/charts'

const spec: ChartSpec = {
  kind: 'doughnut',
  seriesDirection: 'columns',
  holeSize: 65,
  firstSliceAngle: 90,
  dataLabels: { visible: true, showPercentage: true },
}
```

穴サイズの範囲は Excel の [DoughnutHoleSize](https://learn.microsoft.com/en-us/office/vba/api/excel.chartgroup.doughnutholesize) に従います。

### データと系列

エンジンが Excel の規則に従って参照範囲をカテゴリと系列に分けます。文字列の見出しを系列名やカテゴリ名として使います。`headerRow` と `headerColumn` で見出しの有無を明示できます。数値の年を見出しとして指定しても、通常の数値データを名前として扱わずに済みます。系列は現在のセル値を読み取り、再計算のたびに読み直します。

先頭列にカテゴリ、残りの列に系列が並ぶ表には `seriesDirection: 'columns'` を指定します。転置した表には `'rows'` を指定します。既定の `'auto'` は、データの行数が列数より多い場合に列方向を選び、それ以外は行方向にします。行数と列数が同じ場合や、見出し列があり見出し行がすべて日付の場合も行方向です。既定では 1 行または 1 列だけの場合は 1 系列になります。表の形状と意図した系列方向が異なる場合は、方向を明示してください。

たとえば、列方向を指定した次の表では、カテゴリは January と February、系列は Sales と Costs になります。

| Month | Sales | Costs |
| --- | --- | --- |
| January | 10 | 6 |
| February | 15 | 8 |

散布図は最初の列（行方向では最初の行）を共通の X 値、残りの列をそれぞれ Y 系列として扱います。系列の見出しは、列方向では `headerRow`、行方向では `headerColumn` で指定します。X 値が 1、10、100 の場合は、数値の差に応じた間隔になります。参照元に X 値の列がない場合は、点を 1、2、3… の位置に置きます。円グラフは最初の系列を使い、値の絶対値で扇形の大きさを決めます。

### グラフの設定

このページの設定は `ChartSpec` のフィールドです。`ChartSpec` は設定パネルが編集し、`@libraz/formulon-cell/charts` の `layoutChart()` が描画するグラフのモデルです。エンジンはこれらをワークブックのグラフに独自の名前で保存します。名前の一覧は [ワークブックのグラフモデル](/ja/workbook/charts) にあります。`kind` で種類を選びます。縦棒、横棒、折れ線、面では `grouping` に `'clustered'`、`'stacked'`、`'percent-stacked'` を指定できます。円、ドーナツ、散布図では grouping を使いません。積み上げは正と負の値を別々に加算し、100% 積み上げは符号ごとの合計で正規化します。

`scatterStyle` には `'marker'`（既定値）、`'line'`、`'lineMarker'` を指定できます。「要素」では「マーカーのみ」「直線」「直線とマーカー」として選択できます。線はフィルター適用後の参照元の順序で接続し、X 値では並べ替えません。各線分はプロット領域で切り取り、両端が軸範囲外でも領域を横切る部分を描画します。系列の線設定で色・幅・透明度・線種を変更でき、幅 0 では接続線を非表示にします。系列・点に明示したマーカーの表示設定は、種類の既定値より優先します。点の線設定は引き続きマーカーの枠線に使います。3 種類の意味は Microsoft の[散布図スタイルの定義](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/eb0dca58-7fcf-45be-88cd-b3b50aa91020)に従います。`seriesStyles` で `smooth: true` を指定した系列は Excel の平滑線で描画します。「スタイル」では「スムージング」として設定できます。

通常の積み上げで合計が JavaScript の有限数値の範囲を超える場合は、`±Number.MAX_VALUE` で描画を切り詰めます。100% 積み上げでは加算前に正規化し、大きな有限値の比率を保持します。

`emptyCells` には `'gap'`、`'zero'`、`'span'` を指定します。標準の折れ線は 3 種類に対応し、gap は線を途切れさせ、zero は欠測値を 0 として描画し、span は値のある点をつなぎます。積み上げ・100% 積み上げの折れ線と面は、Office の空セル規則に従って常に zero を使います。標準の面、横棒、縦棒、円、ドーナツで span を指定した場合は gap として扱います。散布図は zero では欠けた座標を 0 として扱います。線付きでは gap は座標が欠けた点で線を途切れさせ、span は前後の有効な点を接続します。点のみの散布図では span を gap として扱います。有限でない座標は常に省略し、接続線も途切れさせます。`showHiddenData: true` を指定すると、非表示の行と列の値も描画します。この設定はグラフと一緒に保存され、既定では無効です。

`gapWidth` は棒の幅に対するカテゴリ間の間隔率で、0〜500 を指定できます。既定値は 150 です。`overlap` は集合グラフの系列間の重なり率で、-100 は棒 1 本分の間隔、0 は隙間なし、100 は同じ位置への重なりを表します。積み上げの系列は同じ位置に描画します。`firstSliceAngle` は円とドーナツの開始境界を 12 時の位置から時計回りに回転させる角度で、0〜360 度を指定できます。範囲外の有限値は上下限に収め、有限でない設定値には既定値を使います。

円の扇形の大きさには、最初の系列の有限値の絶対値を使います。0 と欠測値には扇形がありません。加算前に正規化するため、大きな有限値でも比率を保持します。

`palette` で系列の色を指定します。`legend` で凡例の表示と位置を設定します。`xAxis` と `yAxis` はタイトルと数値の範囲を受け取り、カテゴリ軸にはカテゴリ名を表示します。描画時には目盛りとグリッド線も生成します。

### 軸とグラフの設定

「要素」では積み上げ、系列の読み取り方向、空セルの扱いを変更できます。「スタイル」では棒の間隔、集合系列の重なり、円とドーナツの開始角度、ドーナツの穴サイズも設定できます。設定欄は、その項目を使うグラフの種類で有効になります。

各軸の表示、タイトル、逆順を設定できます。数値軸には最小値・最大値、正の `majorUnit`、`numberFormat`、`majorGridlines` も指定できます。数値軸は横棒では X、縦棒・折れ線・面では Y、散布図では X と Y の両方です。円とドーナツには軸がありません。設定画面で最小値・最大値・目盛間隔を空欄にすると、自動に戻ります。カテゴリ軸は項目名を表示し、数値の範囲設定を使いません。

`visible: false` は軸線・ラベル・タイトルを非表示にします。グリッド線の表示は独立しています。目盛間隔を指定した場合、実効最小値を起点に目盛を作ります。例えば範囲が 3〜13、間隔が 5 なら、3・8・13 です。極小の間隔は描画する目盛数を制限するため間引きます。数値ラベルが重なる場合も、グリッド線とは独立して表示するラベルを間引きます。数値書式を指定しない場合は従来の自動書式を維持し、100% 積み上げでは割合を表示します。書式コードを指定すると、データラベルと同じロケールとフォーマッターを使います。Excel の [目盛間隔](https://learn.microsoft.com/en-us/office/vba/api/excel.axis.majorunit)と[目盛ラベルの数値書式](https://learn.microsoft.com/en-us/office/vba/api/excel.ticklabels.numberformat)も参照してください。

`reverseOrder: true` は 1 本の軸を逆順にします。横棒を含め、`xAxis` は横軸、`yAxis` は縦軸です。項目軸を逆順にしても、集合グラフの各項目内の系列順は維持します。値、元の ID、フィルター、点のスタイルの対応は変わりません。数値の上下限と目盛値は、モデル内では昇順を保ちます。横棒は従来どおり最初の項目を上に配置し、Y 軸を逆順にすると下に配置します。既定では目盛ラベルとタイトルを下側・左側の余白に配置し、項目軸の逆順設定で直交する軸を自動移動することはありません。Excel の [ReversePlotOrder](https://learn.microsoft.com/en-us/office/vba/api/excel.axis.reverseplotorder) に対応する設定です。

`crossing` は、その軸のどこで直交する軸が交差するかを指定します。`xAxis.crossing` で縦軸、`yAxis.crossing` で横軸を移動します。設定画面では「自動」「最小値」「最大値」「指定値」を選べます。数値軸には `'min'`、`'max'`、有限の数値を指定でき、数値は実効範囲内に収めます。逆順の設定は交点の位置にも反映します。未指定と `'auto'` は従来の自動位置を維持し、実行時に不正な値が渡された場合も自動位置を使います。

項目軸では、このモジュールの項目間の配置を使います。`'min'` は最初の表示項目の手前、`'max'` は最後の表示項目の後ろです。数値を指定すると、1 から始まる表示項目番号の手前に交点を置きます。番号は四捨五入し、表示項目数の範囲内に収めます。明示した交点には逆順を反映しますが、自動位置は縦棒・折れ線・面では左端、横棒では下端のままです。交点を変えると軸線が移動し、`labelPosition: 'nextTo'` のラベルも追従します。それ以外のラベル位置、タイトル、グリッド線、描画領域の余白、データ描画に使うゼロの基準線は維持します。Excel の [Crosses](https://learn.microsoft.com/en-us/office/vba/api/excel.axis.crosses) と [CrossesAt](https://learn.microsoft.com/en-us/office/vba/api/excel.axis.crossesat) を 1 つのプロパティで指定します。

`labelPosition` で、各軸の数値目盛ラベルと項目ラベルの位置を指定します。`'low'` は X 軸では描画領域の下、Y 軸では左、`'high'` は上と右です。値や項目を逆順にしても、この配置側は変わりません。`'nextTo'` は実際の軸線に追従し、直交する軸に設定した交点も反映します。このモジュールでは横軸の下、縦軸の左に隣接ラベルを置きます。`'none'` はラベルだけを隠し、軸線・タイトル・グリッド線を維持します。未指定や不正な値は従来の下側・左側の配置を使い、設定画面の「自動」は指定を削除します。

上側のラベルはタイトルや凡例の下、右側のラベルは右の凡例の手前に余白を確保します。軸タイトルは下側・左側に配置します。それ以外のラベル位置では、非表示の場合も含めて従来の描画領域の余白を維持します。長い数値ラベルと上側・右側の項目ラベルは省略する場合があり、`aria-label` に全文を保持します。軸に隣接するラベルは描画領域内でデータと重なることがあります。Excel の[目盛ラベルの位置](https://learn.microsoft.com/en-us/office/vba/api/excel.xlticklabelposition)に対応する選択肢です。

`logBase` に 2〜1000 の有限値を指定すると、数値軸を対数目盛にします。設定画面の「対数目盛」を有効にすると底 10 で始まり、「底」で変更できます。チェックを外すと指定を削除します。横棒では X 軸、縦棒・折れ線・面では Y 軸、散布図では両軸を独立して設定できます。この実装では集合の項目グラフと散布図に適用します。積み上げと 100% 積み上げでは設定を保持しますが、描画には使いません。項目軸では使いません。

対数軸には有限の正の値を描画します。ゼロと負数のマークやデータラベルは描画せず、空セルを線で結ぶ設定でも、その値で折れ線を分断します。散布図では両軸の値が描画条件を満たす点を使います。線の接続は、値と範囲を対数座標に変換してから切り取ります。元の ID、フィルター、点のスタイル、表示するデータの値の対応は維持します。

自動の範囲は正のデータを底の累乗まで広げ、描画できる正の値がない場合は 1〜底を使います。正の有限値の上下限は、有効な区間を作れる場合に自動範囲より優先します。同じ値の上下限や、有限の区間を作れない極端な上下限は、正の有限値の範囲に広げます。正でない上下限は無視します。主目盛は底の累乗を使い、極端に広い範囲では間引きます。`majorUnit` は線形目盛用の値として保持し、対数目盛の設定画面では無効になります。自動交点は 1 を実効範囲内に収めた位置で、正でない指定交点も同じ位置を使います。棒と面の塗りつぶしは正の実効最小値を基準にします。不正な底は線形目盛として描画します。Excel の [LogBase プロパティ](https://learn.microsoft.com/en-us/office/vba/api/excel.axis.logbase)と[数値軸の目盛設定](https://support.microsoft.com/en-us/office/change-the-scale-of-the-vertical-value-axis-in-a-chart)も参照してください。

### フィルター、ラベル、色

グラフのヘッダーから「要素」「スタイル」「フィルター」を開きます。変更は「適用」するまで下書きとして保持し、「キャンセル」または Escape で破棄します。「適用」は履歴 1 件として記録され、元に戻す・やり直しに対応します。再描画や言語の変更でも下書きを保持し、シート保護やホストのポリシーでグラフ編集が禁止されると読み取り専用になります。

フィルターで系列や項目の表示を切り替えます。`filter.hiddenSeriesIds` に系列 ID、`filter.hiddenCategoryIds` に項目または XY 点の ID を指定します。ブック内のグラフの系列 ID は `series-0`、`series-1` などで、番号はグラフが各系列に保存しているインデックスです。項目 ID は `category-0`、`category-1`、XY 点の ID は `point-0`、`point-1` です。データを直接渡す場合は、各項目または各点に `id` を指定できます。非表示のデータは軸・凡例・積み上げ・割合の計算から除外し、残る点の元 ID・インデックス・配色を保持します。

`dataLabels` で表示の有無、系列名・項目名・値・割合・凡例キー、区切り文字、位置、数値書式、テキスト色、フォントサイズを設定します。割合は円・ドーナツ・100% 積み上げで使えます。散布図の項目名には X 値、値には Y 値を表示します。位置の選択肢と既定値は種類・積み上げ設定に応じて [Office のデータラベル位置規則](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/e2b1697c-7adc-463d-9081-3daef72f656f)に従います。面とドーナツは自動の中央配置を使います。長い表示を省略した場合も、`aria-label` に全文を保持します。

スタイルでは配色プリセットと個別の色を指定できます。`varyColors` は点ごとに配色を変える設定で、円とドーナツでは既定で有効です。`seriesStyles` の `seriesId` で系列を選び、`points` の `pointId` で個別の点を上書きします。塗りと線には色・透明度（0〜100%）、線には幅・線種、マーカーには表示・形・サイズ・塗り・線を指定できます。系列ごとの `dataLabels` は、グラフ全体のラベル設定より優先します。点の設定は系列から継承する設定より優先します。系列の凡例は系列のスタイル、円・ドーナツの凡例は最初の表示系列の各点のスタイルを使います。

```ts
const styled: ChartSpec = {
  kind: 'column',
  filter: { hiddenSeriesIds: ['series-1'] },
  yAxis: { min: 0, max: 100, majorUnit: 20, numberFormat: '0.0', majorGridlines: true },
  dataLabels: { visible: true, showValue: true, numberFormat: '#,##0.00' },
  seriesStyles: [{
    seriesId: 'series-0',
    fill: { color: '#4472c4' },
    points: [{ pointId: 'category-2', fill: { color: '#ed7d31' } }],
  }],
}
```

設定パネルで行った設定はブックに保存されます。`palette` は各系列の色として書き込むため、ブックから読み直したグラフでは色を `palette` ではなく `seriesStyles` で返します。React と Vue は共通の設定 UI を使います。

### 系列の追加と削除

「スタイル」の「系列の追加」を押すと、系列名、系列の値、軸ラベルの範囲をセル参照で入力するフォームを開きます。散布図では代わりに Y の値と X の値を入力します。必須なのは値だけです。「系列の削除」は選択中の系列を削除します。どちらも「適用」を待たずにブック内のグラフをすぐに変更し、それぞれ履歴 1 件として記録します。下書きでグラフの種類や系列の方向を変更している間は使えず、系列は最低 1 つ残ります。

ホストのコードからは `chart.addSeries(plot, patch)` と `chart.removeSeries(plot, seriesId)` で同じ操作ができます。patch には `values`（散布図では `y`）を指定する必要があり、各参照は別のシートにあっても構いません。エンジンが編集を受け付けない場合は、どちらも `FormulonError` を送出します。

```ts
// chart は上の sheet.addChart() が返した Chart です。
const seriesId = chart.addSeries(0, { values: 'Sheet1!$D$2:$D$9' })
chart.removeSeries(0, seriesId)
```

### グラフモジュールを単独で使う

`@libraz/formulon-cell/charts` から `layoutChart`、`layoutUnsupportedChart`、値の書式の補助関数（`formatChartNumber`、`formatChartValue`）、目盛の補助関数（`formatTick`、`linearScale`、`niceDomain`、`niceStep`、`niceTicks`、`numericDomain`）、グラフの型を読み込めます。この入口はスプレッドシート、計算エンジン、React、Vue、ブラウザに依存しません。

`linearScale(value, { domain: { min, max }, range: { from, to } })` は値を画面上の範囲に対応付け、入力が `null` のときは `null` を返します。`from` を `to` より大きくすると軸が反転します。`formatTick(value, { percent? })` は、ロケールやブラウザに依存せずに目盛ラベルを整形します。`niceTicks(min, max, targetCount?)` は、範囲内の目盛の値を昇順で返します。

`layoutChart({ spec, data, width, height })` はカテゴリまたは XY のグラフデータと `ChartSpec` を受け取り、SVG に対応する要素の一覧を返します。各要素には属性、テキスト、系列・点の識別情報があります。省略可能な `accents` には、系列の自動配色に使うテーマの色を渡します。`layoutUnsupportedChart` は、描画できないグラフに使うプレースホルダーの枠を生成します。

`layoutChart` は `locale` と `formatValue(value, formatCode, locale)` コールバックも受け取ります。単独のフォーマッターは General と一般的な小数・桁区切り・割合の書式に対応し、コールバックが null または undefined を返すと既定処理を使います。スプレッドシートの UI は、自身のフォーマッターで Excel のカスタム書式を処理します。関数を `ChartSpec` の外で渡すため、設定を JSON として扱え、グラフモジュールが計算エンジンに依存しません。

エンジンはグラフのモデルと保存内容を担当します。スプレッドシート側はそれを `ChartSpec` に対応付け、保護、履歴、オブジェクトの位置を担当します。DOM 側は要素一覧を SVG に変換し、操作を担当します。

### Excel 互換の範囲

実装範囲は上記の 2D グラフ 7 種類、カテゴリと系列の解釈、散布図の数値軸、積み上げ、欠測値の扱い、系列・項目のフィルター、データラベル、系列・点のスタイルです。日付軸は項目軸として描画し、近似曲線は描画しません。3D、複合グラフ、株価・等高線・レーダー・統計などの追加の種類はプレースホルダーとして表示します。Excel とピクセル単位で同じ描画は保証しません。

データの配置は [Microsoft のグラフ作成ガイド](https://support.microsoft.com/en-us/excel/get-started/create-a-chart-from-start-to-finish?ad=us&rs=en-us&ui=en-us)を参照しています。空セルの扱いは [Display Blanks As](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/b5c5c694-21d9-437c-9a4a-21e0e843eed8) に従います。描画設定には Excel の [GapWidth](https://learn.microsoft.com/en-us/office/vba/api/excel.chartgroup.gapwidth)、[Overlap](https://learn.microsoft.com/en-us/office/vba/api/excel.chartgroup.overlap)、[FirstSliceAngle](https://learn.microsoft.com/en-us/office/vba/api/excel.chartgroup.firstsliceangle) の定義を使います。

## 次に読むページ

- [ワークブックのグラフモデル](/ja/workbook/charts) — エンジンが保存するデータとセルからの系列の読み取り方。
- [API 一覧](/ja/cell/api) — `Workbook` ファサードとホスト API。
- [埋め込み](/ja/cell/embedding) — full、minimal、embedded の各シート設定。

