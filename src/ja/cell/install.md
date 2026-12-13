---
title: formulon-cell のインストール
description: formulon-cell の表計算 UI キットをインストールしてマウントする方法です。
---

# インストール

Cell のパッケージは `@libraz/formulon` に依存し、Node.js 22 以降が必要です。

コアパッケージをインストールします。

```sh
npm install @libraz/formulon-cell
```

フレームワークを使うアプリケーションでは、アダプターも 1 つ、コアパッケージと同じバージョンでインストールします。

```sh
npm install @libraz/formulon-cell-react react react-dom
npm install @libraz/formulon-cell-vue vue
```

ブラウザーのエントリーポイントでコアのスタイルシートを 1 回だけ読み込みます。`@libraz/formulon-cell/styles.css` には、グリッド、ダイアログ、オーバーレイ、リボン、3 つの組み込みテーマがすべて含まれます。`@libraz/formulon-cell/styles/` 以下の個別ファイル（`tokens.css`、`paper.css`、`ink.css`、`contrast.css`、`toolbar.css`）は、スタイルシートを自分で組み立てる構成向けです。

```ts
import '@libraz/formulon-cell/styles.css'
```

## クイックスタート

スプレッドシートには高さを決めたホスト要素を用意します。`mount()` はホストの子要素を置き換え、ホストが所有する `SpreadsheetInstance` を返します。

```html
<div id="sheet" style="height: 480px; min-height: 320px"></div>
```

```ts
import { mount, Workbook, type SpreadsheetInstance } from '@libraz/formulon-cell'
import '@libraz/formulon-cell/styles.css'

const host = document.querySelector<HTMLElement>('#sheet')!
let instance: SpreadsheetInstance | undefined

try {
  const workbook = await Workbook.createDefault({ locale: 'en' })
  instance = await mount(host, {
    workbook,
    ui: { profile: 'standard' },
    locale: 'en'
  })
} catch (error) {
  showSpreadsheetError(error)
}

// 周囲のビューの後始末フックに登録します。
function disposeView() {
  instance?.dispose()
  instance?.workbook.dispose()
  instance = undefined
}
```

::: tip 2 つの locale 引数
`Workbook.createDefault()` に渡す `locale` は、新しいワークブックのフォントや既定の行の高さなど、ロケールに依存する既定値を決めます。`platform: 'mac'` を指定すると、対応する計測済みの Mac プロファイルからワークブックを作成し、最初のシート名などの既定値もそのプロファイルに従います。`mount()` に渡す `locale` は、UI の言語と Excel プロファイル（表示形式、区切り文字、ローカライズされた関数名）を選びます。どちらも既定は `en` です。

新しいワークブックは、その言語のエンジンの既定値を使います。フォント 0 はプロファイルのテーマにリンクした本文フォント（英語、ドイツ語、フランス語は Aptos Narrow 11、日本語は 游ゴシック 11、中国語は 等线 11、韓国語は 맑은 고딕 11、タイ語は Tahoma 11）で、行の高さは日本語が 18.75 pt、それ以外が 15 pt です。追加したシートにも同じ既定値が付きます。プロファイルを読み込めないとき、`Workbook.createDefault` は拒否されます。
:::

`Workbook.load(bytes, { locale, platform })` も同じ 2 つのオプションを受け取り、そのプロファイルでファイルを開きます。ファイルは自身の既定値を保ちます。`workbook` を指定しないマウントは、マウントの `locale` と明示した `ui.platform`（`mac` または `default`）を使って自分でワークブックを作成し、インスタンスと一緒に破棄します。

## エラーと中止 {#errors-and-cancellation}

`Workbook.createDefault()` は既定の Formulon WASM パッケージを読み込みます。既定のローダーには `SharedArrayBuffer` も COOP/COEP ヘッダーも不要です。WASM や WebAssembly の初期化に失敗すると Promise はリジェクトされ、別のエンジンに黙って切り替わることはありません。`mount()` もマウントできないときはリジェクトされるため、どちらもホストの境界で処理し、空の画面を残さないようにしてください。React と Vue はマウントの失敗を `onError` と `error` イベントで通知し、代わりの表示を描画できます。詳しくは [React / Vue アダプター](/ja/cell/frameworks#mount-errors-and-framework-fallbacks) を参照してください。

`workbook` と `seed` を同時に指定した場合、`mount()` は `TypeError` でリジェクトされます。別の生存中のインスタンスがすでにそのワークブックを表示している場合は、`workbook-in-use` の失敗でリジェクトされます。`spreadsheetFailureOf(error)` は失敗の種類（`disposed`、`feature-disabled`、`unsupported-platform`、`policy-denied`、`protected`、`limit-exceeded`、`workbook-in-use`）を返し、それ以外のエラーには `null` を返します。

完了前にビューが閉じた場合などにマウントを中止するには、`signal` を渡します。中止されたシグナルはマウントをその理由でリジェクトし、マウントが作成したものを解放します。

```ts
const controller = new AbortController()
onViewClose(() => controller.abort())

const instance = await mount(host, { workbook, signal: controller.signal })
```

マウント後に起きた、どの呼び出しからも送出できない失敗（拡張のセットアップ、ホストのプロバイダーのリジェクト、遅れて起きたエンジンの失敗、実行できなかったワークブックの差し替え）は、インスタンスの `error` イベントで通知されます。`source` は `'extension'`、`'host'`、`'engine'`、`'workbook'` のいずれかです。

## ホストのサイズ {#host-sizing}

グリッドはマウント先の要素いっぱいに広がります。ホスト要素か、高さが確定している親レイアウトに高さを指定してください。flex レイアウトでは、ホストを含むパネルに `min-height: 0` が必要になることがよくあります。

```css
.sheet-panel {
  display: flex;
  min-height: 0;
  height: 100%;
}

.sheet-host {
  flex: 1 1 auto;
  min-height: 320px;
}
```

ホストがページから外れるときは `instance.dispose()` を呼びます。`dispose()` の後は、インスタンスの他のメンバーはすべて `disposed` を送出します。`dispose()` 自体は何度呼んでもよく、例外も送出しません。React と Vue のアダプターは、コンポーネントのライフサイクルに合わせてマウントと破棄を行います。

`mount()` に渡したワークブックは呼び出し側の所有のままです。アプリケーションで不要になったら破棄してください。インスタンスが作成したワークブックは、インスタンスと一緒に破棄されます。`update({ workbook })` は呼び出し側が所有する別のワークブックに差し替えます。差し替え前のワークブックをインスタンスが作成していた場合は、差し替え時に破棄されます。1 つのワークブックを同時に表示できる生存中のインスタンスは 1 つだけです。呼び出し側は、マウント中のワークブックを破棄してもかまいません。ただし、破棄したワークブックがマウントされている間は、グリッドへのユーザー入力がイベントハンドラーから例外を投げます。イベントループに戻る前に、インスタンスを破棄するか、`update({ workbook })` で次のワークブックを渡してください。

## スタブエンジンの明示的な利用

`Workbook.createDefault({ engine: 'stub' })` は、テストや小さなデモ向けにメモリ上のエンジンを明示的に選ぶ方法です。WASM を読み込みたくない場合に便利ですが、既定のエンジンと同じワークブック機能は備えていません。`workbook.engine` は `'stub'` を返します。自動的な代替手段にはせず、テストやデモのコードで選択が見えるようにしてください。スタブエンジンにないメンバーは、`StatusCode.NotImplemented` の `FormulonError` を送出します。スタブにはワークブックのプロファイルがないため、スタブのワークブックにはロケールのフォントが付きません。

## 型宣言

公開されている宣言ファイルには、エクスポートされたシンボルのドキュメントコメントが含まれ、エディターのホバーに表示されます。宣言マップは同梱されないため、定義へ移動すると `.d.ts` ファイルが開きます。

UI プロファイルと機能の選択は [オプション](/ja/cell/options)、小さな Vite 設定は [バンドラ設定](/ja/cell/bundler) を参照してください。
