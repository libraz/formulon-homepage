---
description: 'Register formula functions from JavaScript, Python or C: argument kinds, synchronous, asynchronous and streaming results, removal, and what a saved file keeps.'
---

# Add your own functions

Use this when formulas need a function the engine does not have: a lookup into your own data, a call to a service, a value from a live feed. A host function is registered by your program on one workbook, and formulas call it by name as they call a built-in function. The registration lives in the open workbook only. A saved file keeps the formulas that call the function and their last results, not the function.

## Register a function and call it {#register}

`wb.addHostFunction(input, callback)` (Python `add_host_function`, C `fm_workbook_add_host_function`) registers a function and returns its name as registered. The name follows the rules of a defined name, cannot start with `_`, and is matched without regard to case, so `=net_price(...)` calls `Net_Price`. A name the engine already gives a meaning, such as `SUM`, is refused with `StatusCode.AlreadyExists`.

The callback receives the call context first and then one argument per declared parameter. An omitted optional argument arrives as `undefined` in JavaScript and `OMITTED` in Python, and in C `fm_host_call_get_arg_kind` reports an omitted slot as `FM_HOST_ARG_KIND_OMITTED`. A blank cell arrives as `null` (`None`). The callback returns the result. A thrown exception, or in C a status other than `FM_STATUS_OK`, makes the cell read `#VALUE!`, and a `null` result reads `0` as a blank does in a built-in formula.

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

Registering a function recalculates the formulas that already call it. `B3` passes a range to a value parameter, so the function runs once per cell and `SUM` adds the two results.

## Choose how arguments arrive {#argument-kinds}

Each parameter declares a kind with `HostParamKind`:

| Kind | The callback receives |
| --- | --- |
| `Value` (the default) | One value per call. A range passed to it calls the function once per cell, and the results form an array. |
| `Array` | A rectangular grid of values, row by row. A single value arrives as a 1×1 grid. |
| `Reference` | The areas of a reference, each with its sheet name, its rectangle and its values. Blank cells are `null` (`None`). |

A grid returned by the callback spills from the formula cell like a dynamic-array result. `call.caller` names the formula cell of a synchronous call. It is `null` (`None`) when the formula is evaluated outside a cell, such as an ad-hoc evaluation or a conditional-format rule, and for every asynchronous and streaming call. `repeatingCount` (`repeating_count`) makes the last parameters repeat as a group, as `SUM` repeats its numbers.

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

## Answer later {#async}

A function registered with `mode: HostFunctionMode.Async` returns its answer later: a promise in JavaScript, a future with `add_done_callback` in Python, and a token from `fm_host_call_create_token` in C. Until the answer is published, the cell and every formula that reads it show `#BUSY!`. The answer is accepted when it arrives and published by the next calculation, so recalculate after it arrives. Formulas that make the same call with the same arguments share one callback invocation.

`hasPendingHostCalls()` (Python `has_pending_host_calls()`, C `fm_workbook_has_pending_host_calls`) reports whether a call is still waiting for its first answer. In JavaScript, `setHostResultListener` is called after an answer is accepted. The loop below recalculates until no call is waiting, which is also the way to make a save include the answers.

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

A rejected promise, a failed future and `fm_workbook_post_host_failure` make the cell read `#VALUE!`. A promise that never settles leaves the cell at `#BUSY!` and `hasPendingHostCalls()` at `true` until the function is removed, so bound any wait on it.

<HostFunctionDemo />

## Stream values {#stream}

A function registered with `mode: HostFunctionMode.Stream` sends a series of values with `call.emit(value)` and finishes with `call.end()`. Each calculation publishes the latest value sent before it began, and an ended stream keeps its last value. In C, `fm_workbook_post_host_result_value` posts a value with `is_final` 0 and ends the stream with a `NULL` value and `is_final` 1.

`call.setCancelListener(listener)` (Python `set_cancel_listener`) is called when the call is no longer needed: no cell uses it after a calculation, the function is removed, or the workbook is disposed. Stop the feed there. A changed argument is a new call: here `=TICKER("XYZ")` starts a second stream.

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

## Remove a function {#remove}

`wb.removeHostFunction(name)` (Python `remove_host_function`) removes one function and `clearHostFunctions()` removes them all. Calls that were waiting are cancelled, and the formulas that call a removed function read `#NAME?`. `listHostFunctions()` and `getHostFunction(name)` read what is registered.

## Keep callbacks inside the calculation {#callbacks}

A callback runs in the middle of a calculation, on the thread that calculates. The one workbook method it may call is `hasPendingHostCalls()`. Every other method throws `StatusCode.GraphRecalcReentrant` (4005), and a callback that lets it escape leaves the cell at `#VALUE!`. A C function registered with `thread_safe` may also run on the workers of a parallel recalculation. Answers and stream values may be posted from any thread.

In Python, `add_done_callback` is called on the thread that recalculates, so an `asyncio` future has to belong to an event loop running on that thread. A result produced on another thread's loop goes back as the `concurrent.futures.Future` from `asyncio.run_coroutine_threadsafe`.

## What a saved file keeps {#saving}

A formula that calls a host function is saved in the form Excel keeps, with its last result. Excel and Formulon both open such a file with that result, and they recalculate the formula only when something makes them. A saved file stores neither the function nor its registration, so register it again after loading. Registering it then recalculates the formulas that call it.

- `recalcAlways: true` (Python `recalc_always=True`, C `recalc_always`), allowed for synchronous functions only, saves the formula as always calculated, so it is computed again whenever the file is opened. Without a registration it then reads `#NAME?`, as `A2` does below.
- A call still waiting at save time is saved as `#VALUE!`. A save does not wait for answers; run the loop from [Answer later](#async) first.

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

## Open a workbook that calls add-in functions {#add-in-calls}

A workbook saved by Excel can call functions from an add-in, stored as `_xll.NAME(...)`, or functions of a linked workbook, stored as `[1]!NAME(...)`. A host function registered as `NAME` answers both, and the formulas are saved back in the same form. Until a recalculation reaches such a cell, it shows the value Excel saved.

Every function the workbook calls must be registered. A call to one that is not reads `#NAME?` once it is recalculated, by a full recalculation or after one of its inputs changes. A call qualified with a sheet, such as `Sheet1!NAME(...)`, reads `#NAME?` even when `NAME` is registered.

## Read next

- [Custom cells and formula hints](/cell/custom-cells#host-functions): host functions on a mounted spreadsheet, offered in the formula editor and repainted as results arrive.
- [WASM](/api/wasm#host-functions), [Python](/api/python#host-functions) and [C](/api/c#host-functions) API: every host function method and type.
- [Formula engine](/workbook/formula-engine#qualified-built-in-calls): qualified calls and add-in prefixes.
- [Error model](/compatibility/errors): `#BUSY!` and `GraphRecalcReentrant`.
