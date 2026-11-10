---
description: 'Create a worksheet table, use structured references in formulas, add a totals row, resize the table as rows arrive, and list or remove tables.'
---

# Work with tables

Use this when a range of records should behave as an Excel table: formulas address its columns by name, and the table grows with its data.

## Create a table

Write the header and the data first, then call `ws.addTable({ range, name, columns })` (Python `add_table(TableInput(...))`). With a header row the caller writes the header cells, and the column names are read from them; `columns`, when given, must match those cells. The call returns a `Table` handle.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales', columns: ['Region', 'Sales'] })

  const props = table.getProperties()
  console.log(table.name, props.headerRow, props.columns.map((c) => c.name).join()) // Sales true Region,Sales
  console.log(table.getStyleOptions().styleName) // TableStyleMedium2
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales", columns=["Region", "Sales"]))

    props = table.get_properties()
    print(table.name, props.header_row, ",".join(c.name for c in props.columns))  # Sales True Region,Sales
    print(table.get_style_options().style_name)  # TableStyleMedium2
```

:::

A table name follows Excel's rules: it cannot look like a cell address, contain a space or collide with another table or defined name. A range that overlaps another table, a PivotTable or an array formula is refused with `StatusCode.PreconditionFailed`.

## Refer to the table in formulas

A structured reference names the table and a column: `Sales[Sales]` is the data of the `Sales` column, and `Sales` alone is the whole data body. The references follow the table when it moves or grows, and a rename rewrites them.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales', columns: ['Region', 'Sales'] })
  ws.setFormula('D1', '=SUM(Sales[Sales])')
  ws.setFormula('D2', '=ROWS(Sales)')
  ws.setFormula('D3', '=XLOOKUP("West",Sales[Region],Sales[Sales])')

  console.log(ws.getValue('D1'), ws.getValue('D2'), ws.getValue('D3')) // 210 2 90

  table.rename('Revenue')
  console.log(ws.getFormula('D1')) // =SUM(Revenue[Sales])
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales", columns=["Region", "Sales"]))
    ws.set_formula("D1", "=SUM(Sales[Sales])")
    ws.set_formula("D2", "=ROWS(Sales)")
    ws.set_formula("D3", '=XLOOKUP("West",Sales[Region],Sales[Sales])')

    print(ws["D1"], ws["D2"], ws["D3"])  # 210.0 2.0 90.0

    table.rename("Revenue")
    print(ws.get_formula("D1"))  # =SUM(Revenue[Sales])
```

:::

## Add a totals row

`table.update({ totalsRow: true })` (Python `update(totals_row=True)`) adds a row below the table and grows its range by one. The row starts empty; `setColumnTotals(column, ...)` gives a column a function or a label. A built-in function is written as `SUBTOTAL` with the 1xx code, so it skips rows a filter hides.

::: code-group

```js run [JavaScript]
import createFormulon, { TableTotalsRowFunction } from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales', columns: ['Region', 'Sales'] })

  table.update({ totalsRow: true })
  table.setColumnTotals(0, { totalsRowLabel: 'Total' })
  table.setColumnTotals(1, { totalsRowFunction: TableTotalsRowFunction.Sum })

  console.log(JSON.stringify(ws.getValues('A4:B4'))) // [["Total",210]]
  console.log(ws.getFormula('B4')) // =SUBTOTAL(109,[Sales])
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableColumnTotalsInput, TableInput, TableTotalsRowFunction, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales", columns=["Region", "Sales"]))

    table.update(totals_row=True)
    table.set_column_totals(0, TableColumnTotalsInput(totals_row_label="Total"))
    table.set_column_totals(1, TableColumnTotalsInput(totals_row_function=TableTotalsRowFunction.SUM))

    print(ws["A4:B4"])  # [['Total', 210.0]]
    print(ws.get_formula("B4"))  # =SUBTOTAL(109,[Sales])
```

:::

The totals row needs an empty row below the table; otherwise the call throws `StatusCode.PreconditionFailed` and changes nothing. `update({ totalsRow: false })` removes it again.

## Resize the table

Writing below a table does not extend it. `table.update({ range })` sets the new rectangle, which keeps the header row where it is. Inserting rows inside the table with `insertRows` grows it as well.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  const table = ws.addTable({ range: 'A1:B3', name: 'Sales', columns: ['Region', 'Sales'] })
  ws.setFormula('D1', '=SUM(Sales[Sales])')

  ws.setValues('A4', [['North', 50]])
  console.log(ws.getValue('D1')) // 210

  table.update({ range: 'A1:B4' })
  console.log(ws.getValue('D1')) // 260
  console.log(table.getProperties().range.rect.lastRow) // 3
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    table = ws.add_table(TableInput(range="A1:B3", name="Sales", columns=["Region", "Sales"]))
    ws.set_formula("D1", "=SUM(Sales[Sales])")

    ws["A4:B4"] = [["North", 50]]
    print(ws["D1"])  # 210.0

    table.update(range="A1:B4")
    print(ws["D1"])  # 260.0
    print(table.get_properties().range.rect.last_row)  # 3
```

:::

## List, find and remove tables

`ws.listTables()` lists the tables of one sheet, and `wb.table(name)` finds a table on any sheet, since a table name is unique in the workbook. `ws.removeTable(ref)` removes the table definition and keeps the cells. A formula that names the removed table keeps its structured reference and evaluates to `#NAME?`.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
const wb = formulon.Workbook.createDefault()
try {
  const ws = wb.sheet(0)
  ws.setValues('A1', [['Region', 'Sales'], ['East', 120], ['West', 90]])
  ws.addTable({ range: 'A1:B3', name: 'Sales', columns: ['Region', 'Sales'] })
  ws.setFormula('D1', '=SUM(Sales[Sales])')

  console.log(ws.listTables().map((t) => t.name).join()) // Sales
  console.log(wb.table('SALES').name) // Sales

  ws.removeTable('Sales')
  console.log(ws.listTables().length, ws.getValue('B2')) // 0 120
  console.log(String(ws.getValue('D1'))) // #NAME?
} finally {
  wb.dispose()
}
```

```python run [Python]
from formulon import TableInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    ws["A1:B3"] = [["Region", "Sales"], ["East", 120], ["West", 90]]
    ws.add_table(TableInput(range="A1:B3", name="Sales", columns=["Region", "Sales"]))
    ws.set_formula("D1", "=SUM(Sales[Sales])")

    print(",".join(t.name for t in ws.list_tables()))  # Sales
    print(wb.table("SALES").name)  # Sales

    ws.remove_table("Sales")
    print(len(ws.list_tables()), ws["B2"])  # 0 120.0
    print(ws["D1"])  # #NAME?
```

:::

After the removal, every use of the old `Table` handle throws `StatusCode.NotFound`. [Workbook operations](/workbook/operations#tables-and-autofilter) covers table styles, column renames and table AutoFilters.

## Read next

- [Workbook operations](/workbook/operations#tables-and-autofilter): every table option.
- [Defined names](/tasks/names): the other kind of name a formula can use.
- [WASM API](/api/wasm#tables) and [Python API](/api/python#tables): the table members.
