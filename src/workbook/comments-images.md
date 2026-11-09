---
description: Work with cell notes, threaded comments, pictures, shapes, table slicers, and sparkline groups in a workbook, including image bytes and drawing anchors.
---

# Comments and images

The workbook model separates cell notes, threaded discussions, people, and drawing objects, which include pictures, charts, shapes, and table slicers. Sparkline groups are covered here too, because they live in the worksheet extension list beside the drawing. A drawing object is a `Drawing` handle, and `Picture`, `Chart`, `Shape` and `Slicer` are its subclasses; charts share the members below, and chart content is covered in [Charts](/workbook/charts). The APIs expose their stored metadata and media bytes; they do not render drawings.

## Threaded comments and people

`ws.listThreadedComments()` returns a flat file-order list (`ws.listThreadedComments('B2')`, or `(row, col)`, lists only the thread at that cell, and `[]` when it has none; Python `list_threaded_comments(cell=None)`): each thread opener is followed by its replies. A `ThreadedComment` carries its `id` (a GUID string in braces), anchor `cell` (a zero-based `CellAddress`), `personId`, `created` timestamp (a `CivilTime`, Python `datetime`; `null` when the file has none or it cannot be parsed, and the hundredths of a second are dropped), `text`, `parentId` (empty on an opener), `done` state, and UTF-16 `mentions` spans. `wb.listPeople()` reads the workbook person list and `wb.addPerson(person)` adds one (`id` and `displayName` are required, `userId` and `providerId` default to `""`). `ws.addThreadedComment(comment)` takes `created` as a `CivilTime`, a `Date` (read through its local getters) or `null`, and `cell` as a `CellAddress` or an A1 cell (A1 when omitted); it opens a thread at `cell` when `parentId` is empty or omitted and adds a reply otherwise, ignoring `cell`; `ws.updateThreadedComment(id, patch)` changes the `text`, the `mentions` or the resolved state (`done`, accepted on a thread's opening comment only), and `ws.removeThreadedComment(id)` removes a comment. Removing an opener removes its whole thread. `wb.removePerson(id)` throws `StatusCode.ThreadedCommentInvalid` while a comment or mention still names that person, and `StatusCode.NotFound` for an unknown id.

Each thread keeps Excel's legacy note stub synchronized. Row and column insertions and deletions move or remove comment anchors with their cells. Classic notes remain available through `ws.getComment(row, col)`, `ws.listComments()`, and `ws.setComment(row, col, comment)`, where `comment` is `{ text, author? }` and an omitted `author` is `''` (Python `Comment(text, author="")`); `ws.removeComment(row, col)` removes a note, while an empty `text` passed to `setComment` writes an empty note. `ws.listComments()` includes notes anchored on otherwise-empty cells, and `getComment()` returns `null` (Python `None`) when no note is anchored at the cell.

`ws.getCommentVisible(row, col)` reports whether a note is shown without hovering (a Boolean, or `null` when no note is anchored there), and `ws.setCommentVisible(row, col, visible)` shows or hides it while keeping the note's box geometry. `setCommentVisible` throws `StatusCode.NotFound` when no note is anchored at the cell. In Python, `get_comment_visible()` returns a bool, or `None` when no note exists there, and `set_comment_visible()` raises `NotFoundError`. A resave keeps each note's box (`x:Anchor`), its visibility, and the authors table of the comments part, including authors no remaining note names. Adding, removing, or showing a note regenerates the drawing without resetting the other notes' boxes or visibility, and a box follows its note through row and column edits. Each remaining note re-emits its own original `<v:shape>` (fill, stroke, shadow, text-box style, font, size) with only its anchor, visibility, and cell patched; a new note gets the default shape.

The C calls are `fm_sheet_get_threaded_comment_count`, `fm_sheet_get_threaded_comment_at`, `fm_sheet_add_threaded_comment`, `fm_sheet_update_threaded_comment`, `fm_sheet_remove_threaded_comment`, `fm_workbook_get_person_count`, `fm_workbook_get_person_at`, `fm_workbook_add_person`, and `fm_workbook_remove_person`. WASM and Native Node use the matching camelCase methods; Python uses snake_case.

## Image bytes and drawing anchors {#drawing-anchors}

`formulon.getImageInfo(bytes)` recognizes PNG, JPEG, GIF, and BMP bytes and returns `ImageFormat` plus pixel dimensions; it reads no workbook, so it lives on the `formulon` object (Python `formulon.get_image_info(data)`).

`ws.listDrawings()` lists the handles of pictures, charts, shapes, groups, connectors, and other anchored objects; `ws.drawing(objectId)` returns one. The handle is an instance of the class its `kind` selects, and the sheet keeps one handle per object id, so every lookup returns the same object. Narrow with `ws.picture(id)`, `ws.chart(id)`, `ws.shape(id)` or `ws.slicer(id)`, or list one kind with `ws.listPictures()`, `listCharts()`, `listShapes()` or `listSlicers()`. A missing id throws `StatusCode.NotFound`; an object of another kind throws `StatusCode.InvalidArgument`.

| Member | Reads or does |
| --- | --- |
| `drawing.getDrawingProperties()` | `DrawingProperties`: `objectId`, `kind`, anchor kind, `AnchorEditAs`, cell coordinates, offsets and sizes in EMU (English Metric Units; 12,700 per point), `name`, `description`, `mediaPath`, and `imageFormat` |
| `picture.getProperties()` | `PictureProperties`: `{ format, widthPx, heightPx, bytes }`, a copy of the picture's media. Fails with `StatusCode.NotFound` when the media part is missing |
| `drawing.sheet`, `objectId`, `kind` | The hosting sheet, the object's id in its drawing, and its kind. They stay readable after the object is removed |

`ws.addPicture(bytes, { name, description, anchor })` accepts a one-cell or two-cell `anchor` (`anchorKind`, `editAs`, `row`, `col`, offsets, `widthEmu`, `heightEmu`) and returns the `Picture`. Existing absolute anchors can be read through `getDrawingProperties`, but this API cannot insert an absolute anchor. `AnchorEditAs` controls how a two-cell picture follows edits. A zero width or height uses the probed pixel size in EMU. `ws.removeDrawing(objectOrId)` removes a picture, chart, shape or slicer frame, leaves the other drawing objects, and throws `StatusCode.NotFound` for an unknown id; unused media is removed when no object references it. One-cell and two-cell picture anchors update with row and column insertions and deletions. Once an object is removed, every member of its handle but `sheet`, `objectId` and `kind` throws `StatusCode.NotFound`.

`rename(name)`, `setAnchor(anchor)`, `setZOrder(index)` and `snapshot()` are members of `Picture` and `Chart`. A `Shape` has `rename`, `setZOrder` and `snapshot` too (its anchor changes through `shape.update`), and a `Slicer` has `setZOrder`. A slicer has no `rename` or `snapshot`: its name ties the drawing frame to the slicer parts, so it cannot change. Python passes the anchor as a `DrawingAnchor`, as in `picture.set_anchor(DrawingAnchor(row=2, col=0))`. `setAnchor` moves or resizes the object while keeping its id, name, and other elements (for a picture, crop, rotation, and flips). It accepts one-cell or two-cell placements; a zero width or height keeps the current size. `setZOrder(index)` moves the object to an index of `ws.listDrawings()`, where `0` is the back and the last index is the top. `snapshot()` captures an opaque, versioned byte string containing the object's list position, element, relationships, and media or chart parts. `ws.restoreDrawing(bytes)` replaces the object with the same id at its recorded position and returns its handle, or accepts `{ newId: true }` to add a copy on top with a fresh id. A snapshot can be restored into another sheet. Parsed drawings are required, which includes drawings loaded from XLSB; a retained XLSB drawing the reader cannot lift reports `StatusCode.IoDrawingUnparseable`.

The C calls are `fm_get_image_info`, `fm_sheet_get_drawing_object_count`, `fm_sheet_get_drawing_object_at`, `fm_sheet_get_picture`, `fm_sheet_add_picture`, `fm_sheet_remove_drawing`, `fm_sheet_set_drawing_anchor`, `fm_sheet_set_drawing_z_order`, `fm_sheet_snapshot_drawing`, and `fm_sheet_restore_drawing`; they take the sheet index and object id that a handle carries. The renderer and hit testing remain outside this API.

::: code-group

```js [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='), c => c.charCodeAt(0))

console.log(formulon.getImageInfo(png)) // { format: 1, widthPx: 1, heightPx: 1 }
const picture = ws.addPicture(png, { name: 'dot', anchor: { row: 0, col: 0 } })
console.log(ws.listDrawings().map((d) => d.getDrawingProperties().name))
console.log(picture.getProperties().bytes.length)
const snapshot = picture.snapshot()
picture.setAnchor({ row: 2, col: 0 })
picture.setZOrder(0)
ws.removeDrawing(picture)
const restored = ws.restoreDrawing(snapshot) // same id, same position
ws.removeDrawing(restored)
console.log(ws.listThreadedComments().length, wb.listPeople().length) // 0 0
```

```python [Python]
import formulon
from formulon import DrawingAnchor, Workbook

png = bytes.fromhex('89504e470d0a1a0a0000000d4948445200000001000000010804000000b51c0c020000000b4944415478da6364f80f00010501012718e3660000000049454e44ae426082')
with Workbook.create_default() as wb:
    ws = wb[0]
    print(formulon.get_image_info(png))
    picture = ws.add_picture(png, name='dot', anchor=DrawingAnchor(row=0, col=0))
    print([d.get_drawing_properties().name for d in ws.list_drawings()])
    print(len(picture.get_properties().bytes))
    snapshot = picture.snapshot()
    picture.set_anchor(DrawingAnchor(row=2, col=0))
    picture.set_z_order(0)
    ws.remove_drawing(picture)
    restored = ws.restore_drawing(snapshot)
    ws.remove_drawing(restored)
    print(len(ws.list_threaded_comments()), len(wb.list_people()))
```

:::

Pictures, charts, and shapes are written to XLSB as a sheet drawing. A drawing that also holds slicer frames, SmartArt, or other non-chart graphic frames is not linked. Classic notes and threaded comments are omitted. `deferredFeatureCount` on the `wb.saveWithDiagnostics(WorkbookFormat.Xlsb)` result (Python `save_with_diagnostics(format=...)`, `deferred_feature_count`) reports these omissions; an unlinked drawing counts once per sheet, not once per picture. A drawing loaded from XLSB is listed and editable like an XLSX drawing; one the reader cannot lift is retained verbatim and passes through on save. See [File formats](/workbook/file-formats) for the full boundary. Legacy note text and regenerated comment VML geometry approximate Excel.

## Drawing shapes

`ws.listShapes()` lists the handles of the `xdr:sp` shapes and text boxes, `xdr:cxnSp` lines and connectors, and `xdr:grpSp` groups of a sheet's drawing in z-order, back first; the children of a group are not listed. `shape.getProperties()` returns `ShapeProperties`: `objectId`, `kind` (`DrawingObjectKind`), the anchor fields read as in `getDrawingProperties`, `name`, `presetGeometry` (empty for custom geometry or a group), `text` (paragraphs joined with `\n`), `textBox`, `fillKind` and `lineKind` (`ShapePaint`), `fillColor` and `lineColor` (a `Color` when the kind is `Solid`, else `null`), `lineWidthEmu` (0 without a width), `rotation` in 60000ths of a degree, and `hidden`.

`ws.addShape(spec)` appends a shape on top and returns its `Shape` handle; a sheet without a drawing gets one, and existing drawing content is kept. `shape.update(patch)` applies only the keys `patch` names and keeps the rest of the shape's XML. `ws.removeDrawing(shape)` removes a shape, connector, or group with its children. A key left out of an update is not applied. `fillKind` and `lineKind` also accept `null`, meaning unchanged, so a value read from `getProperties()` can be passed straight back; `null` for any other key, an unknown key, or an anchor key (`editAs`, `from*`, `to*`, `widthEmu`, `heightEmu`) without `anchorKind` throws `TypeError`. `objectId` and `kind` are ignored. An insert needs `anchorKind` and defaults `presetGeometry` to `rect` and `name` to `Shape <id>`; a `presetGeometry` that names a line or connector geometry makes a connector, which holds no text. Giving `anchorKind` applies the whole anchor (`editAs`, `from*`, `to*`, `widthEmu`, `heightEmu`), and an update cannot change the anchor kind. `fillKind` and `lineKind` must be `Solid` or `None` on input. Shapes the record cannot express are listed with `ShapePaint.Other` or empty fields and pass through a save unchanged. Shapes follow row and column edits as pictures do.

::: code-group

```js [JavaScript]
import createFormulon, { AnchorKind, ShapePaint } from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const shape = ws.addShape({
  anchorKind: AnchorKind.TwoCell,
  fromRow: 1, fromCol: 1, toRow: 4, toCol: 4,
  presetGeometry: 'roundRect',
  text: 'Review',
  fillKind: ShapePaint.Solid, fillColor: '#FFF2CC',
})
shape.update({ text: 'Approved', rotationDeg: 0 })
const props = shape.getProperties()
console.log(props.text, props.fillColor.rgb.toString(16)) // Approved fffff2cc
```

```python [Python]
from formulon import AnchorKind, ShapePaint, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    shape = ws.add_shape(
        anchor_kind=AnchorKind.TWO_CELL,
        from_row=1, from_col=1, to_row=4, to_col=4,
        preset_geometry="roundRect",
        text="Review",
        fill_kind=ShapePaint.SOLID, fill_color="#FFF2CC",
    )
    shape.update(text="Approved", rotation_deg=0)
    props = shape.get_properties()
    print(props.text, hex(props.fill_color.rgb))  # Approved 0xfffff2cc
```

:::

A shape colour is a `'#RRGGBB'` string or a `Color` on input and a `Color` on read; a `null` `fillColor`, `lineColor`, `fillKind` or `lineKind` in an update clears that paint, and a key left out is unchanged.

Python takes the same fields as keyword arguments to `add_shape()` and `shape.update()` (`anchor_kind`, `from_row`, `preset_geometry`, `fill_kind`, `fill_color`, and so on; those of `update()` default to `UNCHANGED`, and `None` clears `fill_kind`, `line_kind`, `fill_color` and `line_color`) and returns `list_shapes()` as a list of `Shape` handles; `shape.get_properties()` returns `ShapeProperties`. The C calls are `fm_sheet_get_shape_count`, `fm_sheet_get_shape_at`, `fm_sheet_add_shape`, `fm_sheet_update_shape`, and `fm_sheet_remove_shape`, with the `fm_shape_info_t` record; `fm_sheet_add_shape` and `fm_sheet_update_shape` take an `fm_shape_patch_t`.

## Table slicers

`ws.listSlicers()` lists the handles of the table slicers a sheet hosts; `slicer.getProperties()` returns `SlicerProperties` with the slicer's `name`, `caption`, slicer cache (`cacheName`), `tableName` and `columnName`, `style`, `columnCount`, `rowHeightEmu`, `sortOrder` (`SlicerSortOrder`), `crossFilter` (`SlicerCrossFilter`), anchor, and `objectId`, the id of its frame in the sheet's drawing. A slicer is addressed by that `objectId`: `ws.slicer(objectId)` returns the handle. The selection itself lives in the table's AutoFilter, not in the slicer. Slicers over a pivot cache pass through a save untouched and are not listed.

`ws.addSlicer(table, column, spec)` creates a slicer over a 0-based column of a workbook-wide table index (see `wb.listTables()`) and returns its `Slicer` handle; the table may live on another sheet. It writes the slicer and cache parts, relationships, content types, the `Slicer_*` defined name, and the drawing frame. The spec needs the two-cell anchor `fromRow`, `fromCol`, `toRow` and `toCol` (the four offsets are optional and default to 0) and defaults `name` and `caption` to the column name, `rowHeightEmu` to 241300 EMU, and `columnCount` to 1. `slicer.update(patch)` changes the caption, style (`null` removes it), item columns, row height, sort order, cross filter, and anchor; the name cannot be updated, and a `name`, `objectId`, `cacheName`, `tableName`, `columnName` or `anchorKind` key in the patch is ignored so a `getProperties()` record can be passed back. An unknown key throws `TypeError`, and `null` for any key but `style` throws `StatusCode.InvalidArgument`. `ws.removeDrawing(slicer)` removes the slicer with its frame, removes its cache once no slicer uses it, and drops the sheet's drawing when the slicer was its last object. Removing a table or a sheet, or deleting the rows or columns under a slicer's frame, removes the slicers bound to it the same way. A loaded slicer survives a resave with all its parts, and its frame moves with row and column edits.

Table slicers loaded from an `.xlsx` source are not written to `.xlsb` and are counted in `deferredFeatureCount`. Python uses `list_slicers()`, `add_slicer(table, column, SlicerInput(...))` (the anchor is the required `from_row`, `from_col`, `to_row` and `to_col`), `slicer.update()`, and `remove_drawing()`. The C calls are `fm_sheet_get_slicer_count`, `fm_sheet_get_slicer_at`, `fm_sheet_add_slicer`, `fm_sheet_update_slicer`, and `fm_sheet_remove_slicer`, with `fm_slicer_info_t` for the read record and `fm_slicer_patch_t` for add and update.

## Sparkline groups

`ws.listSparklineGroups()` lists the `x14:sparklineGroups` of a sheet's worksheet extension list in document order. A `SparklineGroup` carries its `type` (`SparklineType`: `Line`, `Column`, `Stacked`), the series, negative, axis, marker, first, last, high, and low colours, the matching `markers`, `high`, `low`, `first`, `last`, and `negative` toggles, `displayXAxis`, `displayHidden`, the axis scaling (`minAxisType`, `maxAxisType`, `manualMin`, `manualMax`), the date axis (`dateAxis`, `dateAxisRange`), `lineWeight`, `emptyCellsAs` (a `BlanksAs`: `Zero`, `Gap` or `Span`; an absent attribute reads as `Zero`), and its `sparklines`. Each `Sparkline` is a data `source` (a `SheetRect`, or `null` when the stored range text does not parse, in which case the stored text is kept for a round trip) and the `location` cell (a `CellAddress`) that shows it. On input `source` is a `SheetRect` or a sheet-qualified A1 range (an unqualified one resolves on the receiving sheet) and `location` a `CellAddress` or an A1 cell. `dateAxisRange` is a `SheetRect`, `null` when the group has none or its stored text does not parse; input takes a `SheetRect`, an A1 range or `null`. A colour whose `kind` is `ColorKind.None` is absent, and `manualMin` / `manualMax` are `null` when the bound is not set.

`ws.addSparklineGroup(spec)` appends a group and returns its index; `spec.sparklines` must hold at least one sparkline, and any other field left out takes the default of a new line group. `ws.updateSparklineGroup(index, patch)` is a partial update: a key left out keeps its value, `null` clears `manualMin`, `manualMax` and `dateAxisRange` (no other key accepts it), and a record from `listSparklineGroups()` can be passed back. It rewrites the modelled attributes, colours, and date range, and keeps the group's unmodelled attributes and children (`rightToLeft`, `uid`, unknown extensions). A `spec.sparklines` replaces the group's sparklines and must not be empty; leaving it out keeps them. `ws.removeSparklineGroup(index)` removes a group. Groups are addressed by position, and adding or removing one shifts later indices. Python uses `list_sparkline_groups()`, `add_sparkline_group()`, `update_sparkline_group()` (keyword-only, defaulting to `UNCHANGED`), and `remove_sparkline_group()`; the C calls are `fm_sheet_get_sparkline_group_count`, `fm_sheet_get_sparkline_group_at`, `fm_sheet_get_sparkline_at`, `fm_sheet_add_sparkline_group`, `fm_sheet_update_sparkline_group` (its `items` argument replaces the sparklines, and `NULL` keeps them), and `fm_sheet_remove_sparkline_group`. Sparkline groups are written to `.xlsb`, except groups whose references cannot be encoded, which `deferredFeatureCount` counts.
