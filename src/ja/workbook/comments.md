---
description: ブック内のセルのメモ、スレッド形式のコメント、コメントに登場する人物を扱う方法です。
---

# コメントとメモ {#threaded-comments-and-people}

ワークブックモデルは、セルノート、スレッド形式の議論、人物を分けて扱います。このページではこの 3 つを扱い、画像、グラフなどの描画オブジェクトは [画像と描画](/ja/workbook/images) で扱います。

<CellFeatureDemo feature="comments" />

## できること

- スレッド形式のコメントと返信を読み取る: [スレッドの読み取り](#スレッドの読み取り)
- コメントを追加、更新、削除する: [コメントの追加・更新・削除](#コメントの追加・更新・削除)
- 従来のノートを扱い、ポインターを合わせなくてもノートを表示・非表示にする: [ノート](#ノート)、[ノートの表示](#ノートの表示)

## スレッドの読み取り

`ws.listThreadedComments()` はファイル内の順序で平坦化したリストを返します。各スレッドの開始コメントの直後に返信が並びます。`ws.listThreadedComments('B2')` や `(row, col)` はそのセルのスレッドだけを返し、なければ `[]` です。Python は `list_threaded_comments(cell=None)` と書きます。

`ThreadedComment` は次のフィールドを持ちます。

| フィールド | 意味 |
| --- | --- |
| `id` | 波括弧付きの GUID 文字列 |
| `cell` | アンカー。0 始まりの `CellAddress` |
| `personId` | 人物の ID |
| `created` | 時刻。`CivilTime`（Python は `datetime`）で、ファイルに値がない場合と解析できない場合は `null`。100 分の 1 秒は切り捨てられます |
| `text` | コメントの本文 |
| `parentId` | 開始コメントでは空 |
| `done` | 解決状態 |
| `mentions` | メンションの範囲。JavaScript では UTF-16 コード単位、Python ではコードポイント |

オフセットは改行を 1 文字として数えます。`.xlsx` ファイルは改行を 2 文字として数えるため、読み込みと保存で相互に変換し、改行の後ろのメンションも位置を保ちます。

## コメントの追加・更新・削除

`ws.addThreadedComment(comment)` は、`parentId` が空か省略なら `cell` にスレッドを開始します。それ以外なら `cell` を無視して返信を追加します。次の 2 つのキーは複数の形を受け付けます。

| キー | 受け付ける値 |
| --- | --- |
| `created` | `CivilTime`（UTC として読みます）、`Date`（UTC の年月日時分秒として読みます）、`null`（固定した時計、なければ現在時刻）。Python は aware な `datetime` を UTC に変換し、naive な `datetime` と `date` は UTC として読みます |
| `cell` | `CellAddress` か A1 形式のセル（省略すると A1） |

`ws.updateThreadedComment(id, patch)` は `text`、`mentions`、解決状態を変更します。`done` はスレッドの開始コメントにだけ指定できます。

`ws.removeThreadedComment(id)` はコメントを削除します。開始コメントを削除するとスレッド全体を削除します。

## 人物

`wb.listPeople()` はワークブックの人物リストを読み取り、`wb.addPerson(person)` で人物を追加します。人物のフィールドは次のとおりです。

| フィールド | 動作 |
| --- | --- |
| `displayName` | 必須 |
| `id` | 省略すると GUID が生成されます |
| `userId`、`providerId` | 省略すると `null` |

空の `id` と `providerId` は `StatusCode.InvalidArgument` で失敗します。

`wb.removePerson(id)` は次の場合に失敗します。

| 条件 | 結果 |
| --- | --- |
| コメントやメンションがその人物をまだ参照している | `StatusCode.InvalidArgument` |
| 存在しない ID | `StatusCode.NotFound` |

## スレッドの保存

各スレッドは Excel の従来型ノートのスタブと同期します。`.xlsx` の保存では、このノートをプロファイルのロケールの UI 言語で、改行を CRLF にした書式なしの 1 つの run として書きます。Excel が保存するときと同じく、スレッドの返信を作成日時、次に ID の順に並べます。

スレッド自体のテキストも改行を CRLF にして書き、返信を同じ順に並べます。日本語の文言は実測したもので、ほかの言語は Excel がその UI 言語で使う文言です。行や列を挿入または削除すると、コメントのアンカーもセルと同じ規則で移動または削除されます。

## ノート

従来型ノートには次のメンバーを使います。

| メンバー | 動作 |
| --- | --- |
| `ws.getComment(row, col)` | ノートを返します。そのセルにノートがなければ `null`（Python は `None`） |
| `ws.listComments()` | ノートを列挙します。値のないセルに付いたノートも含みます |
| `ws.setComment(row, col, comment)` | ノートを設定します。`comment` は `{ text, author? }` |
| `ws.setComment(row, col, null)` | ノートを削除します。ノートがなければ何もしません |

`author` を省略するか空にすると作成者なしとなり、`null` として読み戻されます。Python は `Comment(text)` と書き、`author` は `None` です。`setComment` に空の `text` を渡すと、削除ではなく空のノートが書き込まれます。

ファイルから読み込んだノートは、フォントごとに分かれた書式付きの run を保存後も保ちます。API でノートのテキストを設定すると、run は書式のないテキストに置き換わります。

## ノートの表示

`ws.getCommentVisible(row, col)` は、ノートがホバーなしで表示されているかを真偽値で返します。そのセルにノートがなければ `null` です。`ws.setCommentVisible(row, col, visible)` は、ノートのボックスの位置情報を保ったまま表示・非表示を切り替えます。

| 条件 | JavaScript | Python |
| --- | --- | --- |
| ノートがないセルへの `setCommentVisible` | `StatusCode.NotFound` で失敗 | `set_comment_visible()` が `NotFoundError` を送出 |
| ノートがないセルへの `getCommentVisible` | `null` | `get_comment_visible()` が `None` を返す（ノートがあればブール値） |

## ノートの再保存

再保存では、各ノートのボックス（`x:Anchor`）、表示状態、コメントパーツの作成者テーブルが保持され、どのノートからも参照されていない作成者も残ります。ノートの追加、削除、表示を行うと、他のノートのボックスや表示状態をリセットせずに描画を再生成し、ボックスは行・列の編集でノートに追随します。

残る各ノートは、元の `<v:shape>`（塗り、線、影、テキストボックスのスタイル、フォント、サイズ）をそのまま出力し、アンカー、表示状態、セルだけを書き換えます。新しいノートには既定の図形が付きます。

## スレッドコメントと人物のバインディング

C の呼び出しは `fm_sheet_get_threaded_comment_count`、`fm_sheet_get_threaded_comment_at`、`fm_sheet_add_threaded_comment`、`fm_sheet_update_threaded_comment`、`fm_sheet_remove_threaded_comment`、`fm_workbook_get_person_count`、`fm_workbook_get_person_at`、`fm_workbook_add_person`、`fm_workbook_remove_person` です。WASM と Native Node は対応する camelCase、Python は snake_case のメソッドを使います。

## 次に読むもの

- [画像と描画](/ja/workbook/images) ─ 画像、描画アンカー、ノートとスレッドコメントの `.xlsb` への書き出し（[XLSB への保存](/ja/workbook/images#xlsb-への保存)）
