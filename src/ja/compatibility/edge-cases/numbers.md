---
description: 'Excel が浮動小数点の残差を 0 にする場所、15 桁での丸めと打ち切り、Formulon がビット単位で再現するソルバーと確率分布の結果を説明します。'
---

# 数値と丸め

Excel は、すべての計算で IEEE 754 の生の結果を返すわけではなく、すべての結果を表示桁の 10 進に丸めるわけでもありません。以下の経路にはそれぞれ固有の規則があり、Formulon はそのすべてに従います。

## 残差が 0 になる場所

2 進の浮動小数点では、`0.5-0.4-0.1` に約 `-2.78E-17` の誤差が残ります。Excel がこの誤差を 0 にするのは、特定の場所だけです。

| 数式 | Excel | 規則 |
| --- | --- | --- |
| `=0.5-0.4-0.1` | `0` | セル数式の一番外側の `+` または `-` では、左の被演算子の 2 進指数を基準とした 8 ULP（最下位桁の間隔の 8 倍）以内で 0 に近い結果を 0 にします。 |
| `=(0.5-0.4-0.1)` | `-2.7755575615628914E-17` | 式全体を括弧で囲むと、一番外側の演算に対する規則は適用されません。 |
| `=0.5-0.4-0.1=0` | `FALSE` | 比較演算は生の値を見ます。 |
| `=SUM(0.5,-0.4,-0.1)` | `0` | `SUM`、`AVERAGE`、`SUBTOTAL`、`AGGREGATE` は、最後の加算だけにこの規則を適用し、その直前の部分和を基準にします。 |
| 同じ 3 つの数値に対する `=SUMIF(A1:A3,"<>x")` | `-2.7755575615628914E-17` | `SUMIF` は適用しません。 |

各行は別々の経路を確認するため、1 つが合うだけでは、ほかの経路の一致は確認できません。最後の加算ではなく途中の加算すべてで 0 に丸めると、長い合計式の結果が変わります。Windows プロファイルでは、Mac 版と異なる演算経路に、実測した Windows 版の丸め規則も適用します。

## 桁数、丸め、書式

- 数値の文字列化では、有効数字 15 桁を保ちます。`=VALUETOTEXT(1234567890123456)` は `"1234567890123450"` です。
- 文字列から数値への変換でも、有効数字 15 桁を打ち切りで保ちます。
- `ROUND` 系（`ROUNDUP` を含む）は有効数字 15 桁の 10 進表現に基づいて丸めるため、2 進数の誤差で 1 単位増えることはありません。`ROUNDUP(0.1+0.2,1)` は 0.3 です。
- `MROUND` は入力した 10 進の値ではなく 2 進の値で計算します。`=MROUND(6.05,0.1)` は 6 です。
- 負の底の奇数乗根は計算しますが、分数のべき乗をすべて計算するわけではありません。`=(-8)^(1/3)` は `-1.9999999999999998` で、`=(-8)^(2/3)` は `#NUM!` です。
- 乗算、`^`、`POWER` は、結果が非正規化数（double の正規化範囲より小さい値）になると 0 にします。
- 数値書式には固有の規則があります。分数書式の整数部にはロケールの桁区切りが付き、非正規化数の科学表記の指数は整数部のプレースホルダー数に従い、小数 127 桁の上限は保存された書式に対して検査します。

すべての段階に同じ丸め処理を使うと、これらの結果が変わります。

<CompatCasesDemo group="float" />

## golden に残る最下位桁

次の Mac ja-JP の golden は、最下位桁まで照合する例です。スイートの指定、またはケースごとの上書きによって、いずれも実効の絶対・相対許容誤差を 0 としています。各 golden には Excel ビルド、取得日時、入力、比較条件が記録されています。ブラウザー上の表とは別に、ソースの回帰ケースとして示しています。

| 数式 | Excel から取得した数値 | 確認する挙動 |
| --- | --- | --- |
| `=NUMBERVALUE("9999999999999999")` | `9999999999999990` | 文字列からの変換を、Excel の有効桁数で打ち切ります。[Golden: `integer_digits_truncated`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/numbervalue_rules.golden.json)。 |
| `=ROUNDUP(2.675,2)` | `2.6799999999999997` | セルには `2.68` と表示できても、内部の double は違いを持ちます。[Golden: `round_digit_string_roundup_cents`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/math.golden.json)。 |
| `=ROUND(99.995,2)` | `100` | 小数の丸めが整数部へ桁上がりします。[Golden: `round_digit_string_round_carry`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/math.golden.json)。 |
| `=RATE(10,-100,1000)` | `-1.963351707292562E-10` | 数学的に厳密な 0 に置き換えず、Excel のソルバーが返す微小な残差を再現します。[Golden: `rate_zero_outcome`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/financial.golden.json)。 |
| `=NORM.DIST(17.947,-3.482,1.962,FALSE)` | `2.538700187017102E-27` | 広い絶対許容誤差で、分布の裾の微小な非ゼロ値を見落とさないようにします。[Golden: `norm_dist_pdf_far_tail`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/distributions.golden.json)。 |
| `=NORM.DIST(39,1,1,FALSE)` | `0` | Excel が 0 にする領域を、別のケースで確認します。[Golden: `norm_dist_pdf_flushed`](https://github.com/libraz/formulon/blob/main/tests/oracle/targets/mac-365-ja_JP/golden/distributions.golden.json)。 |

## ソルバーと分布関数

`RATE`、`IRR`、`XIRR`、`YIELD` は、初期推定値や解けない場合を含め、Excel のソルバーの挙動に合わせています。分布の裾と逆関数、桁落ちする分散、列同士が従属する回帰は、それぞれ異なる数値計算の経路を通ります。単純な支払額や平均では、これらの経路には達しません。入力と比較条件は [RATE / IRR](https://github.com/libraz/formulon/blob/main/tests/oracle/cases/financial.yaml)、[XIRR](https://github.com/libraz/formulon/blob/main/tests/oracle/cases/xirr_search.yaml)、[YIELD](https://github.com/libraz/formulon/blob/main/tests/oracle/cases/financial_dcc.yaml)、[回帰分析](https://github.com/libraz/formulon/blob/main/tests/oracle/cases/regression_advanced.yaml)のケース群で確認できます。

## どのホストでも同じビット

`EXP`、`LN`、`LOG`、`LOG10`、`POWER`、`SIN`、`COS`、`TAN`、`SEC`、`CSC`、`COT`、`ASIN`、`ACOS`、`ATAN`、`ACOT`、`ATAN2` はホストの数学ライブラリを使わずに計算するため、どのホストでも同じビットを返し、ネイティブ版と WASM 版の結果も一致します。これらを使う関数も同じ計算を使います。分布関数とその逆関数、財務関数、`LINEST`、`LOGEST`、`IM*` 関数のほか、エンジン内部で使う指数・対数・べき乗・三角関数が該当します。

## 次に読む

- [日付と時刻](/ja/compatibility/edge-cases/dates) — 日付のシリアル値、和暦、1904 年日付システム。
- [互換性をどこまで詰めているか](/ja/compatibility/edge-cases) — ほかの分野と、比較の成功が示す範囲。
