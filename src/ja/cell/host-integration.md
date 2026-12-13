---
title: ホスト統合
description: 保存、信頼済み更新、ステータス表示、印刷、ネイティブ連携を formulon-cell へ接続します。
---

# ホスト統合

`formulon-cell` はスプレッドシートの画面を提供します。ファイル、認証、クラウドへの保存、ネイティブのプリンター、モーダルのレイアウトは、通常は周囲のアプリケーションが担当します。`SpreadsheetInstance` のメソッドとイベント、`host` のプロバイダーが、その役割分担の境界になります。

## ワークブックを読み込み、保存する

ホストがすでにファイルを持っている場合は、マウント前にバイト列を読み込みます。ユーザーがダウンロードやアップロードを求めたら、同じ `Workbook` を保存します。

```ts
import { mount, SAVE_FORMATS, Workbook } from '@libraz/formulon-cell'

const bytes = new Uint8Array(await file.arrayBuffer())
const workbook = await Workbook.load(bytes, { locale: 'en', platform: 'default' })
const instance = await mount(host, { workbook, locale: 'en' })

function downloadWorkbook() {
  const { bytes, format } = instance.workbook.save()
  download(new Blob([bytes], { type: SAVE_FORMATS[format].mimeType }), `workbook${SAVE_FORMATS[format].extension}`)
}
```

`Workbook.load(bytes, options?)` は、渡された `locale` と `platform`（既定は `'en'` と `'default'`）の計算プロファイルでファイルを開きます。スプレッドシートのマウントに使うものと同じ値を渡してください。読み込んだファイルは自身の既定値を保ちます。

新しいワークブックでは、`workbook` を省略して `mount()` に作成させるか、ホストで先にデータを入れる必要があれば `Workbook.createDefault()` で明示的に作成します。

`instance.update({ workbook: next })` はホスト要素を作り直さずにワークブックを差し替え、差し替えが済むと `workbook` を発行します。インスタンスが破棄するワークブックは [インストール](/ja/cell/install#host-sizing) で説明しています。

手動計算のワークブックはファイルにある古い値を保ち、別のプラットフォームやロケールのプロファイルで開いても再計算しません。自動計算のワークブックは再計算します。［古い値の書式設定］がオン（既定）のとき、値が古い数式は取り消し線とエラーチェックの三角形で表示されます。

## 保存したファイルに残るもの {#saved-state}

cell 層は保存時にワークブックのオブジェクトをエンジン経由で書き込むため、ファイルを開き直すと保存したときの状態に戻ります。

- テーブルのスタイル、見出し行と集計行、縞模様（行・列）、最初の列と最後の列の設定、列ごとの集計、テーブル自身のオートフィルター。独自のテーブルスタイルとピボットテーブルスタイル。
- 保存された定義からの編集を含むピボットテーブル。
- グラフ、図形、画像、スパークライン、スライサー。
- シートの保護、ブックの構成の保護、範囲の編集の許可（パスワードはソルト付きのハッシュで保存）。
- 各シートの表示状態: アクティブシート、選択範囲、スクロール位置、ウィンドウ枠の固定と分割、ズーム、表示モード、数式の表示、アウトライン記号と折りたたんだグループ。
- 計算方法の設定: 計算モード、保存前の再計算、R1C1 参照形式、表示桁数で計算、1904 年から計算。
- 表示状態を含むメモ、ハイパーリンク、入力規則のリスト元、フィルターの色と並べ替え、名前付きスタイル、シート見出しの色。

- 列フィルターの条件。比較は比較として、相対的な日付の期間は動的フィルターとして、チェックリストで残した日付は日付グループの項目として、And または Or で結んだ 2 つ目の比較は 2 条件のユーザー設定フィルターとして保存し、読み込むと同じ条件に戻ります。ユーザー設定リストによる並べ替えのレベルは、そのリストと一緒に保存します。

描画したインク、ウォッチ、すべてのメモの表示はスプレッドシートの表示状態で、保存されません。

手動計算モードでは、ワークブックで保存前の再計算をオフにしていない限り、`save()` は先に再計算します。`F9` と `Shift+F9` は変更のあった部分を再計算します。既定のプラットフォームでは `Ctrl+Alt+F9` と `Ctrl+Alt+Shift+F9` がファイルを開いたときのキャッシュ値も含めてすべての数式を再計算します。`mac` プラットフォームには Mac 版と同じくこのキーがありません。

## 読み込みと保存の損失レポート {#file-loss-reports}

エンジンは、読み取れなかったものと書き込めなかったものを数えます。

- `workbook.loadLosses` は、読み込み時にリーダーが落としたり後回しにしたりしたものを一覧にします。デコードできなかった数式、定義名、パーツ、スキップした機能、不明なコンテンツタイプです。
- `workbook.save()` の結果の `losses` は、その保存で起きたものを一覧にします。ダウングレードした数式、後回しにした機能、落としたパーツとリレーションシップ、番号を振り直したパーツです。

損失のないファイルではどちらも空です。

```ts
for (const { id, phase, count } of workbook.loadLosses) {
  console.warn(`${phase}: ${id} x${count}`)
}

const { losses } = workbook.save()
if (losses.length > 0) warnBeforeUpload(losses)
```

落としたパーツと落としたリレーションシップは重なるため、各カウンターは別の項目として扱い、合計しません。

## `.xlsb` で保存する {#save-as-xlsb}

`workbook.save({ format: 'xlsb' })` はバイナリ形式で書き出します。`format` の既定は読み込んだときの形式で、新しいワークブックでは `xlsx` です。`SAVE_FORMATS` は各形式の拡張子と MIME タイプを返します。スタブエンジンは `.xlsb` を書き出せず、例外を送出します。

組み込みの［名前を付けて保存］の確認は、ホスト側の保存処理用に `@libraz/formulon-cell/toolbar` からエクスポートされています。

```ts
import { SAVE_FORMATS } from '@libraz/formulon-cell'
import { saveWithPrompts } from '@libraz/formulon-cell/toolbar'

const saved = await saveWithPrompts(instance)
if (saved) download(saved.bytes, `workbook${SAVE_FORMATS[saved.format].extension}`)
```

`format` を指定しない場合、`saveWithPrompts(instance, { format?, host? })` はまず［名前を付けて保存］ダイアログでファイルの種類を尋ねます。ファイルを書き出し、内容の一部が失われる場合は、確定する前にユーザーに確認します。確認ダイアログには保存で省かれるものが一覧されます。

バイナリ形式のライターは画像、グラフ、図形、メモ、スレッド形式のコメント、オートフィルター、ページ設定を保持し、形式が保持できない既定のサイズやシートビューは既定値として書き出します。

バイナリ形式で符号化できないセキュリティ記述子を持つ保護範囲や、数式のしきい値を持つデータバーのように、まったく書き出せない内容があると `.xlsb` の保存は拒否されます。ダイアログはその機能とシートを示して `.xlsx` での保存を提案し、`saveWithPrompts` は `.xlsx` のバイト列で解決します。ユーザーがキャンセルすると `null` で解決します。

## Watch Window のワークブック名を更新する {#live-workbook-name}

Watch Window にホストが管理するファイル名を表示するには `host.workbookName` を渡します。プロバイダーはパネルの描画時に呼ばれるため、スプレッドシートを再マウントせずに名前を変えられます。

```ts
let currentFilename: string | null = 'report.xlsx'
const instance = await mount(host, {
  workbook,
  host: { workbookName: () => currentFilename },
})

function renameWorkbook(name: string | null) {
  currentFilename = name
  instance.dialogs.close('watchWindow')
  instance.dialogs.open('watchWindow')
}
```

Watch Window に表示するセルは `instance.watches` で読み書きできます。

## ステータスバー {#status-bar}

セル単位の変更には `cell`、まとめて適用された変更には `change` を使います。数式の再計算後に計算結果から作る状態をホストで表示する場合は、`recalc` が便利です。1 つのまとまりの `cell` イベントは計算の後に届くため、リスナーは計算済みの値を読み取ります。

```ts
const offBatch = instance.on('change', (event) => {
  if (event.status === 'applied') queueSave()
})

const offCell = instance.on('cell', ({ sheet, at, value }) => {
  draftStore.update({ sheet, at }, value)
})

const offRecalc = instance.on('recalc', () => updateCalculatedSummary())

function disposeHostBindings() {
  offBatch()
  offCell()
  offRecalc()
  instance.dispose()
  workbook.dispose()
}
```

任意の `uploadStatus` オプション（React と Vue ではプロパティ）で、ホストの保存状態をステータスバーに表示できます。保存を始めるタイミングと成否はホストが決めます。

```ts
const instance = await mount(host, { uploadStatus: 'saved' })

async function saveToCloud() {
  instance.update({ uploadStatus: 'saving' })
  try {
    await api.save(instance.workbook.save().bytes)
    instance.update({ uploadStatus: 'saved' })
  } catch (error) {
    instance.update({ uploadStatus: 'error' })
    throw error
  }
}
```

`'saved'`、`'saving'`、`'error'` はホストが制御する状態を表示し、`null` は表示を消します。`macroRecording` も同じ考え方で、`true` は記録中、`false` は記録可能だが停止中、`null` は非表示です。`update({ macroRecording })` または React / Vue の対応するプロパティで変更します。

## ホストから変更を書き込む

ホストには書き込みの経路が 2 つあります。`Workbook` と `Sheet` のファサードからの書き込みはホストのコードで、操作ポリシーとシートの保護は適用されません。事前入力、サーバーからの差分、ホストが許可済みの下書きの復元に使います。

```ts
instance.workbook.batch(() => {
  const sheet = instance.workbook.sheet(0)
  sheet.setValue('B3', 'Approved')
  sheet.setFormula('C3', '=B3&" / "&TEXT(TODAY(),"yyyy-mm-dd")')
})
```

マウント中のワークブックでは、`workbook.batch()` は計算を 1 回にまとめ、元に戻す単位を 1 つ記録します。何も書き込まないまとまりは計算しません。

ユーザーの編集と同じ基準で判定したい書き込みには `applyChanges()` を使います。各変更はセルを A1 形式の文字列か `{ row, col }` で指定し（`sheet` を省略するとアクティブなシート）、`input` の文字列か、型付きのエンジンの `Value`（任意で `formula` も）を持ちます。第 2 引数は必須です。`history` は `'record'` か `'reset'` で、`origin` は省略でき、`host:` に続けてラベルを書きます。

```ts
const result = instance.applyChanges(
  [
    { at: 'B3', input: 'Approved' },
    { at: 'C3', input: '=B3&" / "&TEXT(TODAY(),"yyyy-mm-dd")' },
  ],
  { history: 'record', origin: 'host:server-sync' },
)

if (result.status === 'refused') reportRefusal(result.rejections)
```

更新をユーザーの元に戻す操作に含める場合は `history: 'record'` を、元に戻す履歴を消去する新しいスナップショットには `history: 'reset'` を使います。どの履歴モードでも全部か無しかで適用されます。適用された書き込みは `change` も発行します。2 つの経路の違いは [埋め込み](/ja/cell/embedding#host-owned-updates-and-user-commands) で比較しています。

結果には次のフィールドがあります。

- `status` は `'applied'` か `'refused'` です。
- `applied` は内容が変わったセルです。
- `rejections` は拒否を決めた理由です。
- `range` は書き込んだ矩形です。貼り付けやフィルの対象（行全体や列全体を含む）、またはまばらな書き込みの外接矩形で、拒否された場合とシートをまたぐ場合は `null` です。既存の内容と同じ内容を書き込んだセルは `range` に含まれますが、`applied` には含まれません。

## ユーザーの権限に合わせる

操作ポリシーはアプリケーションの状態として管理し、ユーザーの権限が変わったら `instance.update({ policy })` を呼びます。たとえば、確認者には `viewerPolicy()`、編集者には `fixedFormPolicy(ranges)` を使います。ヘルパーと `InteractionPolicy` のフィールドは [オプション](/ja/cell/options#interaction-policy) で説明しています。

<CellEmbedDemo scenario="host-sync" />

## プリンタープロファイル {#printer-profiles}

ブラウザーの印刷 API では、物理プリンターの印刷可能領域を取得できません。デスクトップアプリや Electron のホストは、把握しているプリンタープロファイルを `host` で渡し、ユーザーがプリンターを変えたときに更新できます。

```ts
const host = {
  printerProfiles: [
    {
      id: 'office-a4',
      name: 'Office printer',
      paperSize: 'A4',
      orientation: 'portrait',
      printableBounds: { top: 0.17, right: 0.17, bottom: 0.17, left: 0.17 },
    },
  ],
  printerProfileId: 'office-a4',
  refreshPrinterProfiles: () => window.desktopPrinters.list(),
} as const

const instance = await mount(sheetHost, { host })

await instance.refreshPrinterProfiles()
instance.print('pdf')
```

`PrinterProfile.printableBounds` の単位はインチです。`printerProfileId` は使用するプロファイルを選び、省略するとページ設定に最も合うものが使われます。使用できる用紙サイズと向きの値は、エクスポートされている `PrinterProfile` 型を参照してください。

`instance.refreshPrinterProfiles()` は `host.refreshPrinterProfiles` を呼び、使われている一覧の複製で解決します。ホストが新しい一覧を返せばその一覧、返さなければ前の一覧、一覧が一度も渡されていなければ `null` です。`printerProfilesFromHostDevices(devices)` は、ネイティブ API が返すデバイスの一覧をプロファイルに変換します。用紙の選択肢ごとに 1 つ、選択肢のないデバイスは 1 つのプロファイルになります。一覧は省略できません。

後からプロファイルの一覧や使用するプロファイルを変えるには、新しい `host` を `update()` に渡します。プロバイダーはまとめて置き換わります。プリンターの検出と一覧を更新するタイミングは、引き続きホストが判断します。

## ネイティブの画面キャプチャ {#native-screen-capture}

［挿入］→［スクリーンショット］→［画面の領域］は `host.captureScreenClip` を呼びます。ブラウザーのホストでは省略でき、ネイティブアプリでは画像の URL か `{ src, alt }` を返せます。

```ts
const instance = await mount(host, {
  host: {
    captureScreenClip: async () => {
      const image = await window.desktopCapture.selectRegion()
      return image ? { src: image.dataUrl, alt: image.description } : null
    },
  },
})

const image = await instance.captureScreenClip()
```

ユーザーがキャンセルした場合は `null` を返します。権限の確認とキャプチャの実装はホストが担当します。

## 印刷とホストのレイアウト

組み込みの印刷には `instance.print()`、PDF 出力には `instance.print('pdf')` を呼びます。`instance.printDocument()` は、アクティブシートのページ設定に基づく印刷用ドキュメントを `{ html, cssVars }` で返します。`@page` ルールにページ設定を持つ単独の HTML ドキュメントと、解決済みの設定値です。印刷範囲が大きすぎて作れない場合は、コード `PRINT_RESOURCE_LIMIT` のエラーを送出します。

ホストが独自の印刷ボタンを用意する場合は、`instance.dialogs.open('pageSetup')` でページ設定を開きます。

グリッドを表示できる大きさをスプレッドシートの親要素に確保し、浮動ダイアログをモーダルや全画面の境界内に収める場合は、その親要素を `overlays.root` に渡してください。周囲のレイアウトは [埋め込みガイド](/ja/cell/embedding) と [モーダルとオーバーレイのガイド](/ja/cell/modals) を参照してください。

## 次に読むページ

- [フックとコンポーザブル](/ja/cell/hooks) — 選択範囲、編集の通知、言語設定を共有するコントロール。
- [API 一覧](/ja/cell/api) — インスタンスとワークブックの入口。
- [React / Vue アダプター](/ja/cell/frameworks) — 各フレームワークでのホスト用プロパティとイベント。
- [テーマ](/ja/cell/theming) — グリッドとホストのコントロールの見た目をそろえる。
