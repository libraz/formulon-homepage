---
title: 言語を切り替える
description: 利用者の言語変更に合わせて、formulon-cell の表示文言、数式構文、ワークブックプロファイル、ホスト側 UI を同期します。
---

# 言語を切り替える

`formulon-cell` の言語切り替えは、グリッド周辺のラベルにとどまりません。組み込みロケールを選ぶと、UI 辞書と対応する Formulon のワークブックプロファイルも切り替わるため、数値形式、日付、真偽値、区切り文字、数式バーの文字列が同じ設定に従います。

関数名はプロファイルに別名がある場合だけ変換されます。日本語で変換される関数名はごく一部で、簡体字中国語、韓国語、タイ語では保存用の英語名が維持されます。

ホスト側から切り替えるときは、マウント済みの `SpreadsheetInstance` を使います。`instance.i18n.locale` が確定済みのロケールを返し、`instance.update({ locale })` は変更全体を完了するか、例外を送出して現在のロケールを保ちます。

## 一連の動作を試す

<LocaleSwitchDemo />

このデモでは、ワークブックをマウントしたまま、セレクター、UI のラベル、ワークブックプロファイル、計算結果、ローカライズされた入力を順に切り替えます。ワークブックに保持された正規数式と、ローカライズされた表示を比較できます。モーダル、検索と置換、コメント編集、フィルターメニュー、Mac の関数の引数パレットが開いている場合と、エンジンがプロファイル変更を拒否した場合の動作は、以下で説明します。

## 初期ロケールと切り替え UI を設定する

マウント時には、組み込みの短い ID または正しい言語・地域タグを渡します。組み込みセレクターは、アプリケーションが独自の言語メニューを持つ場合に備えて、明示的に有効にします。

```ts
import { mount, Workbook } from '@libraz/formulon-cell'
import '@libraz/formulon-cell/styles.css'

const workbook = await Workbook.createDefault({ locale: 'de-DE' })
const instance = await mount(host, {
  workbook,
  locale: 'de-DE',
  ui: {
    profile: 'full',
    features: { localeSwitcher: true },
  },
})

console.log(instance.i18n.locale) // 'de-DE'
console.log(instance.workbook.getProfileId()) // 'win-365-de_DE'
```

組み込み辞書は `en`、`ja`、`de`、`fr`、`zh`、`ko`、`th` の 7 つです。対応するプロファイルの接尾辞は `en_US`、`ja_JP`、`de_DE`、`fr_FR`、`zh_CN`、`ko_KR`、`th_TH` で、繁体字中国語のタグでは `zh_TW` が加わります。`default` プラットフォームでは `win-365-*`、`mac` では `mac-365-*` のプロファイルを使います。

| UI ロケール | 辞書 | default プラットフォーム | Mac プラットフォーム |
| --- | --- | --- | --- |
| `en` または `en-US` | English | `win-365-en_US` | `mac-365-en_US` |
| `ja` または `ja-JP` | 日本語 | `win-365-ja_JP` | `mac-365-ja_JP` |
| `de` または `de-DE` | Deutsch | `win-365-de_DE` | `mac-365-de_DE` |
| `fr` または `fr-FR` | Français | `win-365-fr_FR` | `mac-365-fr_FR` |
| `zh` または `zh-CN` | 中文 | `win-365-zh_CN` | `mac-365-zh_CN` |
| `zh-TW`、`zh-HK`、`zh-MO`、`zh-Hant` | 中文（`zh` 辞書） | `win-365-zh_TW` | `mac-365-zh_TW` |
| `ko` または `ko-KR` | 한국어 | `win-365-ko_KR` | `mac-365-ko_KR` |
| `th` または `th-TH` | ไทย | `win-365-th_TH` | `mac-365-th_TH` |

プロファイルはタグの言語サブタグで決まります。組み込み言語のタグであれば、地域、script、variant、private-use のサブタグが付いていても、その言語のプロファイルを選びます。たとえば `en-GB` は英語の `win-365-en_US` または `mac-365-en_US` プロファイルを使い、`de-Latn-DE`、`de-DE-posix`、`de-brand` は `de_DE` を使います。

両プラットフォームの `mount()` と `update({ locale })` は、同じ規則でタグを解決します。`instance.i18n.locale` には指定したタグが確定値として残り、組み込みセレクターでは `en-GB` が短い `en` の選択肢として表示されます。

`x-private` のようにプロファイルのない言語のタグは、`update()` ではワークブックの現在のプロファイルを保ち、`mount()` では既定の `en_US` プロファイルになります。

例外は中国語だけで、地域か script によって 2 つのプロファイルを選び分けます。`zh-TW`、`zh-HK`、`zh-MO` と `Hant` script（`zh-Hant`）は、`zh_CN` ではなく繁体字中国語のプロファイル（`zh_TW`。Mac の既定フォントも専用です）を選びます。script は地域より優先されるため、`zh-Hans-HK` は `zh_CN` を選びます。

UI のラベルは引き続き `zh` 辞書（簡体字）です。繁体字のラベルが必要な場合は、同じタグで `instance.i18n.override('zh-TW', dictionary)` と完全な辞書を追加してください。プロファイルはタグに従います。

`Workbook.createDefault({ locale })` も同じ規則でタグを読み、組み込み言語にないロケールは `en_US` の既定値になります。

`localeSwitcher` はどのプロファイルでも初期状態では無効です。マウント時の `ui.features.localeSwitcher: true` か、`update({ ui })` で有効にします。独自の言語メニューを持つホストは無効のままにし、自分のコントロールから `instance.update({ locale })` を呼びます。

## ホスト側から切り替える {#change-language-from-the-host}

```ts
function changeLanguage(next: string) {
  try {
    instance.update({ locale: next })
  } catch {
    showLanguageError('スプレッドシートは現在の言語を維持しました。')
    return
  }

  savePreference(instance.i18n.locale)
  renderProfile(instance.workbook.getProfileId())
}

const off = instance.i18n.on('change', ({ locale }) => {
  languageMenu.value = locale
})
```

`update({ locale })` はマウント済みインスタンスから見ると原子的に動作します。プロファイルを変える前に、インライン編集または数式バーの編集を現在のロケールで確定します。次にワークブックのプロファイルを変更し、読み戻してから 1 回だけ再計算します。

次の場合は失敗します。

- 表示中のモーダル、検索と置換、コメント編集、フィルターメニューが開いている場合は切り替えを拒否します。`FormulonError` を送出し、画面、その下書き、現在のロケールを保持します。
- 編集を確定できない、エンジンがプロファイルを拒否する、読み戻した値が想定外になる、または再計算に失敗した場合は、マウントが以前のプロファイルと UI ロケールを復元して例外を送出します。

同じロケールを指定した呼び出しは成功し、再計算は行いません。

変更に成功すると `keys: ['locale']` の `update` が発行され、`i18n.on('change')` が新しい文字列を通知します。組み込みのセレクターでユーザーが変えた場合は、`source: 'user'` の `update` が発行されます。

ラベルの上書きと購読は [国際化](/ja/cell/i18n) にまとめています。

### テーマフォント {#theme-fonts}

ロケールを切り替えると、テーマフォントの書体も表計算ソフトと同じように変わります。テーマの見出し・本文フォントにリンクしたフォントの名前は、エンジンがワークブックのテーマと現在のプロファイルから決めます。日本語プロファイルで開いたシートのテーマリンクのセルはテーマの日本語書体で描かれ、UI を英語に切り替えると、ワークブックを開き直さなくてもすぐにテーマの欧文書体になります。

フォントの文字セットで書体が選ばれることはありません。フォントレコードを持たない図形のテキストは、プロファイルの用字系に対応するテーマの本文書体を使います。

### Mac の関数の引数パレット {#function-arguments-palette-on-mac}

Mac では、開いている関数の引数パレットが数式の下書きを所有しています。この下書きをその場で翻訳できないため、`update({ locale })` は例外を送出し、パレットと下書きを開いたまま以前のロケールを維持します。パレットを閉じるか編集を確定してから、もう一度切り替えてください。

## カスタム ID と地域タグ {#custom-ids-and-regional-tags}

辞書の解決では、BCP 47 またはアンダースコア形式のタグから言語部分を取り出します。そのため `en-US`、`en_US`、`en` はすべて英語辞書になります。

`de-brand` のような独自の ID には、`i18n.override()` で追加したホスト独自の完全な辞書を使えます。辞書がない場合も、言語部分が `de` なので組み込みドイツ語辞書へフォールバックします。ワークブックのプロファイルも言語部分で決まるため、`de-brand` は `de` と同じくドイツ語の数式の意味になります。

組み込みの言語部分もホストの辞書も持たない ID は、既定の英語辞書へ解決され、`update()` ではワークブックのプロファイルは変わりません。

```ts
import { type Strings } from '@libraz/formulon-cell'

const brandStrings: Strings = loadBrandDictionary()
instance.i18n.override('de-brand', brandStrings)

// 表示文言はホストの辞書を使います。タグの言語が de なので、
// ワークブックはドイツ語のプロファイルになります。
instance.update({ locale: 'de-brand' })
```

数式のプロファイルを動かさずに UI の文言だけを変える場合は、`locale` はそのままにして、`strings` オプションか、現在のロケールに対する `instance.i18n.override()` で文言を渡します。エンジン側のプロファイルと変換規則は [ワークブックの言語と数式プロファイル](/ja/workbook/language) を参照してください。

## 数式、値、入力の動作 {#formula-value-and-input-behavior}

UI はアクティブなプロファイルを使って編集と表示を行います。ドイツ語のエディターへ `=SUMME(1,5;2)` を入力すると、移植可能な正規数式 `=SUM(1.5,2)` として保存され、ロケール変更後には表示も再びローカライズされます。ドイツ語の間は計算結果が `3,5` と表示され、切り替え後は新しい数値形式に従います。

```ts
const sheet = instance.workbook.sheet(0)

// 数式バー、インラインエディター、クリップボード入力は
// アクティブなプロファイルを使います。UI が完全なローカライズ数式を
// 正規化してから書き込みます。
typeIntoSpreadsheet('=SUMME(1,5;2)')
console.log(sheet.getFormula('A1')) // '=SUM(1.5,2)'
console.log(sheet.getValue('A1')) // 3.5
```

`Sheet.setFormula()` はプログラムから呼ぶ書き込み境界で、正規数式を受け取ります。外部フォームやファイルからローカライズされた数式を受け取ったときは、明示的に変換してから書き込みます。

```ts
const localized = '=SUMME(1,5;2)'
const canonical = instance.workbook.canonicalizeFormula(localized)

sheet.setFormula('A1', canonical)
console.log(canonical) // '=SUM(1.5,2)'
```

ほかのホスト側表示には、対応する読み取りメソッドを使います。

```ts
const display = instance.workbook.localizeFormula('=SUM(1.5,2)')
const facts = instance.workbook.getLocaleFacts()
// アクティブなプロファイルの区切り文字と値の名前
```

`localizeFormula()` と `canonicalizeFormula()` は、アクティブなプロファイルで数式の文字列全体（関数名、区切り文字、十進リテラル、真偽値、エラー名）を変換します。関数名を 1 つだけ変換するには `localizeFunctionName()` と `canonicalizeFunctionName()` を使います。

## React、Vue、拡張、ホスト側フック

アダプターは `locale`、`strings`、`ui.features.localeSwitcher` を同じマウント処理へ渡し、`locale` プロパティが変わると `update()` で反映して、拒否された場合は `onError` / `error` で通知します。ホスト側のコントロールから、`onReady` / `ready` で受け取ったインスタンスの `update({ locale })` を直接呼ぶこともできます。

::: code-group

```tsx [React]
import { useState } from 'react'
import type { SpreadsheetInstance, SpreadsheetUiOptions } from '@libraz/formulon-cell'
import { Spreadsheet } from '@libraz/formulon-cell-react'

const ui: SpreadsheetUiOptions = { profile: 'embedded' }

export function LanguageControl() {
  const [spreadsheet, setSpreadsheet] = useState<SpreadsheetInstance | null>(null)

  return (
    <>
      <Spreadsheet
        locale="en"
        ui={ui}
        onReady={setSpreadsheet}
        onLocaleChange={({ locale }) => savePreference(locale)}
      />

      <button disabled={!spreadsheet} onClick={() => switchTo(spreadsheet, 'ja')}>
        日本語
      </button>
    </>
  )
}

function switchTo(spreadsheet: SpreadsheetInstance | null, locale: string) {
  try {
    spreadsheet?.update({ locale })
  } catch {
    showLanguageError()
  }
}
```

```vue [Vue]
<script setup lang="ts">
import { shallowRef } from 'vue'
import type { SpreadsheetInstance, SpreadsheetUiOptions } from '@libraz/formulon-cell'
import { Spreadsheet } from '@libraz/formulon-cell-vue'

const ui: SpreadsheetUiOptions = { profile: 'embedded' }
const spreadsheet = shallowRef<SpreadsheetInstance | null>(null)

function switchTo(locale: string) {
  try {
    spreadsheet.value?.update({ locale })
  } catch {
    showLanguageError()
  }
}
</script>

<template>
  <Spreadsheet
    locale="en"
    :ui="ui"
    @ready="spreadsheet = $event"
    @locale-change="({ locale }) => savePreference(locale)"
  />
  <button :disabled="!spreadsheet" @click="switchTo('ja')">日本語</button>
</template>
```

:::

`useI18n()`（Vue では対応するコンポーザブル）を使うと、ホスト側コントロールをリアクティブに保てます。拡張はコンテキストの `i18n` から現在の `strings` を読み、`i18n.on('change')` の通知でラベルを更新できます。

永続化には `source: 'user'` の `update` イベントを使い、コンポーネント外のサービスでは `instance.i18n.on()` や `instance.on()` が返す解除関数を保持してください。[フックとコンポーザブル](/ja/cell/hooks) と [React / Vue アダプター](/ja/cell/frameworks) に購読の境界をまとめています。

