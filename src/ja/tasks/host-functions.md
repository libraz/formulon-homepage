---
description: 'JavaScript、Python、C から数式用の独自関数を登録します。引数の種類、同期・非同期・ストリームの結果、削除、保存したファイルに残るものを説明します。'
---

# 独自の関数を追加する

数式に、エンジンにない関数が必要なときに使います。自前のデータを引く関数、サービスを呼ぶ関数、ライブフィードの値を返す関数などです。ホスト関数は、プログラムが 1 つのワークブックに登録する関数で、数式からは組み込み関数と同じく名前で呼び出します。登録は開いているワークブックの中だけに存在します。保存したファイルには、関数を呼ぶ数式とその最後の結果が残り、関数そのものは残りません。

## 関数を登録して呼び出す {#register}

`wb.addHostFunction(input, callback)`（Python は `add_host_function`、C は `fm_workbook_add_host_function`）は関数を登録し、登録された名前を返します。名前は定義名の規則に従い、`_` では始められません。大文字と小文字は区別しないため、`=net_price(...)` は `Net_Price` を呼び出します。`SUM` のように、エンジンがすでに意味を与えている名前は `StatusCode.AlreadyExists` で拒否されます。

コールバックは、最初に呼び出しのコンテキストを受け取り、続いて宣言したパラメーターごとに 1 つずつ引数を受け取ります。省略された省略可能な引数は、JavaScript では `undefined`、Python では `OMITTED` として届きます。C では `fm_host_call_get_arg_kind` が省略された位置を `FM_HOST_ARG_KIND_OMITTED` と報告します。空白セルは `null`（`None`）として届きます。コールバックは結果を返します。例外を投げると（C では `FM_STATUS_OK` 以外のステータスを返すと）セルは `#VALUE!` になります。`null` を返した場合は、組み込み関数の数式の空白と同じく `0` になります。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const name = wb.addHostFunction(
  { name: 'Net_Price', params: [{ name: 'price' }, { name: 'discount', optional: true }] },
  (_call, price, discount) => price * (1 - (discount ?? 0.1)),
)
ws.setValues('A1', [[100], [250]])
ws.setFormula('B1', '=NET_PRICE(A1)')
ws.setFormula('B2', '=net_price(A2, 0.2)')
ws.setFormula('B3', '=SUM(NET_PRICE(A1:A2))')
console.log(name, ws.getValue('B1'), ws.getValue('B2'), ws.getValue('B3')) // Net_Price 90 200 315
console.log(wb.listHostFunctions().map((f) => `${f.name} ${f.minArity}-${f.maxArity}`)) // [ 'Net_Price 1-2' ]
```

```python run [Python]
from formulon import OMITTED, HostFunctionInput, HostParamInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]

    def net_price(_call, price, discount):
        return price * (1 - (0.1 if discount is OMITTED else discount))

    name = wb.add_host_function(
        HostFunctionInput(
            name="Net_Price",
            params=[HostParamInput("price"), HostParamInput("discount", optional=True)],
        ),
        net_price,
    )
    ws["A1"] = 100
    ws["A2"] = 250
    ws["B1"] = "=NET_PRICE(A1)"
    ws["B2"] = "=net_price(A2, 0.2)"
    ws["B3"] = "=SUM(NET_PRICE(A1:A2))"
    print(name, ws["B1"], ws["B2"], ws["B3"])  # Net_Price 90.0 200.0 315.0
    print([f"{f.name} {f.min_arity}-{f.max_arity}" for f in wb.list_host_functions()])  # ['Net_Price 1-2']
```

```c [C]
#include "formulon_c.h"
#include <stdio.h>
#include <string.h>

/* NET_PRICE(price, [discount]): price less the discount, 10% when the discount is omitted. */
static fm_status_t net_price(fm_host_call_t *call, void *user_data) {
  (void)user_data;
  fm_value_t price;
  fm_status_t rc = fm_host_call_get_arg_value_at(call, 0, 0, &price);
  if (rc != FM_STATUS_OK) return rc;
  if (price.kind != FM_VALUE_KIND_NUMBER) return FM_STATUS_INVALID_ARGUMENT; /* the cell reads #VALUE! */

  double discount = 0.1;
  size_t count = 0;
  int32_t kind = FM_HOST_ARG_KIND_OMITTED;
  rc = fm_host_call_get_arg_count(call, &count);
  if (rc == FM_STATUS_OK && count > 1) rc = fm_host_call_get_arg_kind(call, 1, &kind);
  if (rc != FM_STATUS_OK) return rc;
  if (kind == FM_HOST_ARG_KIND_VALUE) {
    fm_value_t given;
    rc = fm_host_call_get_arg_value_at(call, 1, 0, &given);
    if (rc != FM_STATUS_OK) return rc;
    if (given.kind != FM_VALUE_KIND_NUMBER) return FM_STATUS_INVALID_ARGUMENT;
    discount = given.u.number;
  }

  fm_value_t result = {.kind = FM_VALUE_KIND_NUMBER, .u.number = price.u.number * (1 - discount)};
  return fm_host_call_set_result_value(call, &result);
}

static int failed(const char *what, fm_status_t rc) {
  if (rc == FM_STATUS_OK) return 0;
  fprintf(stderr, "%s: %s: %s\n", what, fm_get_status_name(rc), fm_get_last_error_message());
  return 1;
}

int main(void) {
  fm_workbook_t *wb = NULL;
  const char *name = NULL;
  fm_value_t b1, b2;
  fm_host_param_t params[2] = {
      {.name = "price", .kind = FM_HOST_PARAM_KIND_VALUE, .optional = 0},
      {.name = "discount", .kind = FM_HOST_PARAM_KIND_VALUE, .optional = 1},
  };
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = "Net_Price";
  spec.params = params;
  spec.params_count = 2;
  spec.callback = net_price;

  if (failed("create", fm_workbook_create_default(&wb))) return 1;
  int bad = failed("register", fm_workbook_add_host_function(wb, &spec, &name)) ||
            failed("A1", fm_sheet_set_number(wb, 0, 0, 0, 100)) ||
            failed("A2", fm_sheet_set_number(wb, 0, 1, 0, 250)) ||
            failed("B1", fm_sheet_set_formula(wb, 0, 0, 1, "=NET_PRICE(A1)")) ||
            failed("B2", fm_sheet_set_formula(wb, 0, 1, 1, "=net_price(A2, 0.2)")) ||
            failed("read B1", fm_sheet_get_value(wb, 0, 0, 1, &b1)) ||
            failed("read B2", fm_sheet_get_value(wb, 0, 1, 1, &b2));
  if (!bad) {
    printf("%s %g %g\n", name, b1.u.number, b2.u.number); /* Net_Price 90 200 */
    bad = strcmp(name, "Net_Price") != 0 || b1.kind != FM_VALUE_KIND_NUMBER || b1.u.number != 90 ||
          b2.kind != FM_VALUE_KIND_NUMBER || b2.u.number != 200;
  }
  fm_workbook_destroy(wb);
  return bad;
}
```

:::

関数を登録すると、その関数をすでに呼んでいる数式が再計算されます。`B3` は値のパラメーターに範囲を渡しているため、関数はセルごとに 1 回ずつ実行され、`SUM` が 2 つの結果を合計します。

## 引数の受け取り方を選ぶ {#argument-kinds}

パラメーターごとに、`HostParamKind` で種類を宣言します。

| 種類 | コールバックが受け取るもの |
| --- | --- |
| `Value`（既定） | 呼び出し 1 回につき 1 つの値。範囲を渡すとセルごとに 1 回ずつ関数を呼び、結果は配列になる |
| `Array` | 行ごとに並んだ長方形の値のグリッド。単一の値は 1×1 のグリッドとして届く |
| `Reference` | 参照の各領域。領域ごとにシート名、長方形、値を持つ。空白セルは `null`（`None`） |

コールバックが返したグリッドは、動的配列の結果と同じく数式のセルからスピルします。`call.caller` は、同期の呼び出しでは数式のセルを指します。アドホックな評価や条件付き書式のルールのようにセルの外で数式を評価したとき、および非同期とストリームの呼び出しでは、`null`（`None`）です。`repeatingCount`（`repeating_count`）を指定すると、`SUM` が数値を繰り返し受け取るように、末尾のパラメーターがひとまとまりで繰り返されます。

::: code-group

```js run [JavaScript]
import createFormulon, { HostParamKind } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
ws.setValues('A1', [[1, 2], [3, null]])
wb.addHostFunction(
  { name: 'SHAPE', params: [{ name: 'values', kind: HostParamKind.Array }] },
  (_call, values) => `${values.length}x${values[0].length}`,
)
wb.addHostFunction(
  { name: 'AREA_LIST', params: [{ name: 'ref', kind: HostParamKind.Reference }] },
  (_call, ref) => ref.areas.map((a) => `${a.sheetName}:${JSON.stringify(a.values)}`).join(' '),
)
wb.addHostFunction(
  { name: 'WHO', params: [] },
  (call) => (call.caller ? `${call.caller.cell.row},${call.caller.cell.col}` : 'none'),
)
wb.addHostFunction({ name: 'WITH_DOUBLE', params: [{ name: 'x' }] }, (_call, x) => [[x, x * 2]])
ws.setFormula('C1', '=SHAPE(A1:B2)')
ws.setFormula('C2', '=SHAPE(5)')
ws.setFormula('C3', '=AREA_LIST((A1:B1,B2))')
ws.setFormula('C4', '=WHO()')
ws.setFormula('C5', '=WITH_DOUBLE(4)')
console.log(ws.getValue('C1'), ws.getValue('C2')) // 2x2 1x1
console.log(ws.getValue('C3')) // Sheet1:[[1,2]] Sheet1:[[null]]
console.log(ws.getValue('C4'), ws.getValue('C5'), ws.getValue('D5')) // 3,2 4 8
```

```python run [Python]
from formulon import HostFunctionInput, HostParamInput, HostParamKind, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1"] = 1
    ws["B1"] = 2
    ws["A2"] = 3
    wb.add_host_function(
        HostFunctionInput("SHAPE", params=[HostParamInput("values", kind=HostParamKind.ARRAY)]),
        lambda _call, values: f"{len(values)}x{len(values[0])}",
    )
    wb.add_host_function(
        HostFunctionInput("AREA_LIST", params=[HostParamInput("ref", kind=HostParamKind.REFERENCE)]),
        lambda _call, ref: " ".join(f"{a.sheet_name}:{a.values}" for a in ref.areas),
    )
    wb.add_host_function(
        HostFunctionInput("WHO"),
        lambda call: f"{call.caller.cell.row},{call.caller.cell.col}" if call.caller else "none",
    )
    wb.add_host_function(
        HostFunctionInput("WITH_DOUBLE", params=[HostParamInput("x")]),
        lambda _call, x: [[x, x * 2]],
    )
    ws["C1"] = "=SHAPE(A1:B2)"
    ws["C2"] = "=SHAPE(5)"
    ws["C3"] = "=AREA_LIST((A1:B1,B2))"
    ws["C4"] = "=WHO()"
    ws["C5"] = "=WITH_DOUBLE(4)"
    print(ws["C1"], ws["C2"])  # 2x2 1x1
    print(ws["C3"])  # Sheet1:[[1.0, 2.0]] Sheet1:[[None]]
    print(ws["C4"], ws["C5"], ws["D5"])  # 3,2 4.0 8.0
```

:::

## 後から答える {#async}

`mode: HostFunctionMode.Async` で登録した関数は、答えを後から返します。JavaScript ではプロミス、Python では `add_done_callback` を持つ future、C では `fm_host_call_create_token` のトークンを使います。答えが反映されるまで、セルとそれを参照するすべての数式は `#BUSY!` を表示します。答えは届いた時点で受け付けられ、次の計算で反映されるため、届いた後に再計算してください。同じ引数で同じ呼び出しをする数式は、1 回のコールバック呼び出しを共有します。

`hasPendingHostCalls()`（Python は `has_pending_host_calls()`、C は `fm_workbook_has_pending_host_calls`）は、最初の答えを待っている呼び出しがあるかどうかを返します。JavaScript では、答えが受け付けられた後に `setHostResultListener` のリスナーが呼ばれます。次のループは、待っている呼び出しがなくなるまで再計算します。保存に答えを含めるときも同じ方法を使います。

::: code-group

```js run [JavaScript]
import createFormulon, { HostFunctionMode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const rates = { EUR: 1.08, GBP: 1.27 }
wb.addHostFunction(
  { name: 'FX_RATE', mode: HostFunctionMode.Async, params: [{ name: 'currency' }] },
  (_call, currency) => new Promise((resolve) => setTimeout(() => resolve(rates[currency]), 10)),
)
ws.setFormula('A1', '=FX_RATE("EUR")')
ws.setFormula('A2', '=A1*100')
console.log(String(ws.getValue('A1')), String(ws.getValue('A2')), wb.hasPendingHostCalls()) // #BUSY! #BUSY! true

// Recalculate until every call has delivered; the listener wakes the loop after each delivery.
let wake
wb.setHostResultListener(() => wake?.())
while (true) {
  const delivered = new Promise((resolve) => { wake = resolve })
  wb.recalc()
  if (!wb.hasPendingHostCalls()) break
  await delivered
}
wb.setHostResultListener(null)
console.log(ws.getValue('A1'), ws.getValue('A2'), wb.hasPendingHostCalls()) // 1.08 108 false
```

```python run [Python]
from concurrent.futures import Future

from formulon import HostFunctionInput, HostFunctionMode, HostParamInput, Workbook

rates = {"EUR": 1.08, "GBP": 1.27}
requests = []


def fx_rate(_call, currency):
    future = Future()
    requests.append((future, currency))
    return future


with Workbook.create_default() as wb:
    ws = wb[0]
    wb.add_host_function(
        HostFunctionInput("FX_RATE", mode=HostFunctionMode.ASYNC, params=[HostParamInput("currency")]),
        fx_rate,
    )
    ws["A1"] = '=FX_RATE("EUR")'
    ws["A2"] = "=A1*100"
    print(ws["A1"], ws["A2"], wb.has_pending_host_calls())  # #BUSY! #BUSY! True

    # Answer each request, for example from a worker thread or an event loop.
    for future, currency in requests:
        future.set_result(rates[currency])
    wb.recalc()
    print(ws["A1"], ws["A2"], wb.has_pending_host_calls())  # 1.08 108.0 False
```

```c [C]
#include "formulon_c.h"
#include <stdint.h>
#include <stdio.h>
#include <string.h>

/* The token of the call waiting for an answer; the host answers it later, from any thread. */
typedef struct {
  uint64_t token;
  int open;
} pending_t;

static fm_status_t fx_rate(fm_host_call_t *call, void *user_data) {
  pending_t *pending = user_data;
  fm_status_t rc = fm_host_call_create_token(call, &pending->token);
  if (rc == FM_STATUS_OK) pending->open = 1;
  return rc;
}

static void fx_rate_cancelled(uint64_t token, void *user_data) {
  pending_t *pending = user_data;
  if (pending->token == token) pending->open = 0;
}

static int failed(const char *what, fm_status_t rc) {
  if (rc == FM_STATUS_OK) return 0;
  fprintf(stderr, "%s: %s: %s\n", what, fm_get_status_name(rc), fm_get_last_error_message());
  return 1;
}

static const char *show(const fm_value_t *v, char *buf, size_t size) {
  if (v->kind == FM_VALUE_KIND_ERROR) return fm_get_error_display_name(v->u.error_code);
  if (v->kind == FM_VALUE_KIND_NUMBER) snprintf(buf, size, "%g", v->u.number);
  else snprintf(buf, size, "kind %d", (int)v->kind);
  return buf;
}

int main(void) {
  fm_workbook_t *wb = NULL;
  const char *name = NULL;
  pending_t pending = {0, 0};
  fm_value_t a1, a2, a3;
  int32_t waiting = 0;
  char s1[32], s2[32], s3[32];
  fm_host_param_t params[1] = {{.name = "currency", .kind = FM_HOST_PARAM_KIND_VALUE, .optional = 0}};
  fm_host_function_spec_t spec = FM_STRUCT_INIT(fm_host_function_spec_t);
  spec.name = "FX_RATE";
  spec.params = params;
  spec.params_count = 1;
  spec.callback = fx_rate;
  spec.user_data = &pending;
  spec.mode = FM_HOST_FUNCTION_MODE_ASYNC;
  spec.on_cancel = fx_rate_cancelled;

  if (failed("create", fm_workbook_create_default(&wb))) return 1;
  int bad = failed("register", fm_workbook_add_host_function(wb, &spec, &name)) ||
            failed("A1", fm_sheet_set_formula(wb, 0, 0, 0, "=FX_RATE(\"EUR\")")) ||
            failed("A2", fm_sheet_set_formula(wb, 0, 1, 0, "=A1*100")) ||
            failed("read A1", fm_sheet_get_value(wb, 0, 0, 0, &a1)) ||
            failed("pending", fm_workbook_has_pending_host_calls(wb, &waiting));
  if (!bad) {
    printf("%s %d\n", show(&a1, s1, sizeof s1), (int)waiting); /* #BUSY! 1 */
    bad = strcmp(show(&a1, s1, sizeof s1), "#BUSY!") != 0 || waiting != 1 || !pending.open;
  }

  /* The answer arrives: post it as the final result; the next calculation publishes it. */
  fm_value_t rate = {.kind = FM_VALUE_KIND_NUMBER, .u.number = 1.08};
  bad = bad || failed("post", fm_workbook_post_host_result_value(wb, pending.token, &rate, 1)) ||
        failed("recalc", fm_workbook_recalc(wb)) || failed("read A1", fm_sheet_get_value(wb, 0, 0, 0, &a1)) ||
        failed("read A2", fm_sheet_get_value(wb, 0, 1, 0, &a2)) ||
        failed("pending", fm_workbook_has_pending_host_calls(wb, &waiting));
  if (!bad) {
    printf("%s %s %d\n", show(&a1, s1, sizeof s1), show(&a2, s2, sizeof s2), (int)waiting); /* 1.08 108 0 */
    bad = a1.kind != FM_VALUE_KIND_NUMBER || a1.u.number != 1.08 || a2.kind != FM_VALUE_KIND_NUMBER ||
          a2.u.number != 108 || waiting != 0;
  }

  /* A request that cannot be answered ends as a failure; the cell reads #VALUE!. */
  bad = bad || failed("A3", fm_sheet_set_formula(wb, 0, 2, 0, "=FX_RATE(\"XXX\")")) ||
        failed("read A3", fm_sheet_get_value(wb, 0, 2, 0, &a3)) ||
        failed("fail", fm_workbook_post_host_failure(wb, pending.token, "unknown currency XXX")) ||
        failed("recalc", fm_workbook_recalc(wb)) || failed("read A3", fm_sheet_get_value(wb, 0, 2, 0, &a3));
  if (!bad) {
    printf("%s\n", show(&a3, s3, sizeof s3)); /* #VALUE! */
    bad = strcmp(show(&a3, s3, sizeof s3), "#VALUE!") != 0;
  }
  fm_workbook_destroy(wb);
  return bad;
}
```

:::

プロミスの拒否、future の失敗、`fm_workbook_post_host_failure` はセルを `#VALUE!` にします。決着しないプロミスは、関数を削除するまでセルを `#BUSY!` のまま、`hasPendingHostCalls()` を `true` のままにします。待つ時間には上限を設けてください。

<HostFunctionDemo />

## 値をストリームで送る {#stream}

`mode: HostFunctionMode.Stream` で登録した関数は、`call.emit(value)` で値を次々に送り、`call.end()` で終えます。計算のたびに、その計算が始まる前に送られた最新の値が反映され、終えたストリームは最後の値を保ちます。C では `fm_workbook_post_host_result_value` に `is_final` 0 を渡して値を送り、`NULL` の値と `is_final` 1 でストリームを終えます。

`call.setCancelListener(listener)`（Python は `set_cancel_listener`）は、呼び出しが不要になったときに呼ばれます。計算の後にその呼び出しを使うセルがなくなったとき、関数を削除したとき、ワークブックを破棄したときです。フィードはここで止めます。引数が変われば別の呼び出しになり、次の例では `=TICKER("XYZ")` が 2 本目のストリームを始めます。

::: code-group

```js run [JavaScript]
import createFormulon, { HostFunctionMode } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const streams = []
wb.addHostFunction(
  { name: 'TICKER', mode: HostFunctionMode.Stream, params: [{ name: 'symbol' }] },
  (call, symbol) => {
    streams.push(call)
    call.setCancelListener(() => console.log(`stop ${symbol}`))
  },
)
ws.setFormula('A1', '=TICKER("ABC")')
console.log(String(ws.getValue('A1'))) // #BUSY!

const [ticker] = streams
ticker.emit(101)
ticker.emit(102)
wb.recalc()
console.log(ws.getValue('A1')) // 102
ticker.emit(103)
ticker.end()
wb.recalc()
console.log(ws.getValue('A1'), wb.hasPendingHostCalls()) // 103 false
ws.setFormula('A1', '=TICKER("XYZ")')
console.log(String(ws.getValue('A1')), streams.length) // #BUSY! 2
wb.removeHostFunction('TICKER')
console.log(String(ws.getValue('A1'))) // #NAME?
// stop XYZ
```

```python run [Python]
from formulon import HostFunctionInput, HostFunctionMode, HostParamInput, Workbook

streams = []


def ticker(call, symbol):
    streams.append(call)
    call.set_cancel_listener(lambda: print(f"stop {symbol}"))


with Workbook.create_default() as wb:
    ws = wb[0]
    wb.add_host_function(
        HostFunctionInput("TICKER", mode=HostFunctionMode.STREAM, params=[HostParamInput("symbol")]),
        ticker,
    )
    ws["A1"] = '=TICKER("ABC")'
    print(ws["A1"])  # #BUSY!

    first = streams[0]
    first.emit(101)
    first.emit(102)
    wb.recalc()
    print(ws["A1"])  # 102.0
    first.emit(103)
    first.end()
    wb.recalc()
    print(ws["A1"], wb.has_pending_host_calls())  # 103.0 False
    ws["A1"] = '=TICKER("XYZ")'
    print(ws["A1"], len(streams))  # #BUSY! 2
    wb.remove_host_function("TICKER")
    print(ws["A1"])
    # stop XYZ
    # #NAME?
```

:::

## 関数を削除する {#remove}

`wb.removeHostFunction(name)`（Python は `remove_host_function`）は関数を 1 つ削除し、`clearHostFunctions()` はすべて削除します。答えを待っていた呼び出しは取り消され、削除した関数を呼ぶ数式は `#NAME?` になります。登録済みの関数は `listHostFunctions()` と `getHostFunction(name)` で読めます。

## コールバックは計算の中で動く {#callbacks}

コールバックは計算の途中で、計算しているスレッドの上で実行されます。コールバックから呼べるワークブックのメソッドは `hasPendingHostCalls()` だけです。ほかのメソッドは `StatusCode.GraphRecalcReentrant`（4005）を投げ、コールバックがそれを外へ投げるとセルは `#VALUE!` になります。`thread_safe` を付けて登録した C の関数は、並列再計算のワーカーで実行されることもあります。答えとストリームの値は、どのスレッドから送ってもかまいません。

Python では `add_done_callback` が再計算しているスレッドで呼ばれるため、`asyncio` の future はそのスレッドで動くイベントループに属している必要があります。別のスレッドのループで作った結果は、`asyncio.run_coroutine_threadsafe` が返す `concurrent.futures.Future` として返します。

## 保存したファイルに残るもの {#saving}

ホスト関数を呼ぶ数式は、Excel が保持する形で、最後の結果とともに保存されます。Excel も Formulon も、このファイルをその結果のまま開き、何かが再計算を求めるまで数式を計算しません。ファイルには関数もその登録も保存されないため、読み込んだ後にもう一度登録してください。登録すると、その関数を呼ぶ数式が再計算されます。

- `recalcAlways: true`（Python は `recalc_always=True`、C は `recalc_always`）は同期の関数にだけ指定でき、数式を常に計算する数式として保存します。そのため、ファイルを開くたびに計算し直されます。登録がなければ、次の例の `A2` のように `#NAME?` になります。
- 保存の時点で答えを待っている呼び出しは `#VALUE!` として保存されます。保存は答えを待たないため、先に [後から答える](#async) のループを実行してください。

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
let bytes
{
  using wb = formulon.Workbook.createDefault()
  const ws = wb.sheet(0)
  wb.addHostFunction({ name: 'TAX', params: [{ name: 'amount' }] }, (_call, amount) => amount * 0.1)
  wb.addHostFunction({ name: 'STAMP', recalcAlways: true }, () => 'now')
  ws.setFormula('A1', '=TAX(200)')
  ws.setFormula('A2', '=STAMP()')
  ws.setFormula('A3', '=_xll.TAX(50)')
  console.log(ws.getValue('A1'), ws.getValue('A2'), ws.getValue('A3')) // 20 now 5
  bytes = wb.save()
}

using loaded = formulon.Workbook.load(bytes)
const ws = loaded.sheet(0)
console.log(ws.getFormula('A1'), ws.getFormula('A3')) // =TAX(200) =_xll.TAX(50)
console.log(ws.getValue('A1'), String(ws.getValue('A2')), ws.getValue('A3')) // 20 #NAME? 5
loaded.addHostFunction({ name: 'TAX', params: [{ name: 'amount' }] }, (_call, amount) => amount * 0.08)
console.log(ws.getValue('A1'), String(ws.getValue('A2')), ws.getValue('A3')) // 16 #NAME? 4
```

```python run [Python]
from formulon import HostFunctionInput, HostParamInput, Workbook

tax = HostFunctionInput("TAX", params=[HostParamInput("amount")])
with Workbook.create_default() as wb:
    ws = wb[0]
    wb.add_host_function(tax, lambda _call, amount: amount * 0.1)
    wb.add_host_function(HostFunctionInput("STAMP", recalc_always=True), lambda _call: "now")
    ws["A1"] = "=TAX(200)"
    ws["A2"] = "=STAMP()"
    ws["A3"] = "=_xll.TAX(50)"
    print(ws["A1"], ws["A2"], ws["A3"])  # 20.0 now 5.0
    data = wb.save()

with Workbook.load(data) as loaded:
    ws = loaded[0]
    print(ws.get_formula("A1"), ws.get_formula("A3"))  # =TAX(200) =_xll.TAX(50)
    print(ws["A1"], ws["A2"], ws["A3"])  # 20.0 #NAME? 5.0
    loaded.add_host_function(tax, lambda _call, amount: amount * 0.08)
    print(ws["A1"], ws["A2"], ws["A3"])  # 16.0 #NAME? 4.0
```

:::

## アドイン関数を呼ぶブックを開く {#add-in-calls}

Excel で保存したブックは、`_xll.NAME(...)` として保存されたアドインの関数や、`[1]!NAME(...)` として保存されたリンク先ブックの関数を呼ぶことがあります。`NAME` として登録したホスト関数は、そのどちらにも応答し、数式は同じ形で保存し直されます。再計算がそのセルに届くまでは、Excel が保存した値を表示します。

ブックが呼ぶ関数はすべて登録してください。登録していない関数の呼び出しは、完全再計算や入力の変更で再計算されると `#NAME?` になります。`Sheet1!NAME(...)` のようにシートで修飾した呼び出しは、`NAME` を登録していても `#NAME?` になります。

## 次に読む

- [セルの独自表示と数式ヒント](/ja/cell/custom-cells#host-functions): マウントしたスプレッドシートのホスト関数。数式エディターの入力候補に表示され、結果が届くと再描画されます。
- [WASM](/ja/api/wasm#host-functions)、[Python](/ja/api/python#host-functions)、[C](/ja/api/c#host-functions) の API: ホスト関数のすべてのメソッドと型。
- [数式エンジン](/ja/workbook/formula-engine#qualified-built-in-calls): 修飾付きの呼び出しとアドインの接頭辞。
- [エラーモデル](/ja/compatibility/errors): `#BUSY!` と `GraphRecalcReentrant`。
