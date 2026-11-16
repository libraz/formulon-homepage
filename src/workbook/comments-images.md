---
description: Work with cell notes, threaded comments, pictures, shapes, table slicers, and sparkline groups in a workbook, including image bytes and drawing anchors.
---

# Comments and images

The workbook model separates cell notes, threaded discussions, people, and drawing objects, which include pictures, charts, shapes, and table slicers. Sparkline groups are covered here too, because they live in the worksheet extension list beside the drawing. A drawing object is a `Drawing` handle, and `Picture`, `Chart`, `Shape` and `Slicer` are its subclasses; charts share the members below, and chart content is covered in [Charts](/workbook/charts). The APIs expose their stored metadata and media bytes; they do not render drawings.

## Threaded comments and people

`ws.listThreadedComments()` returns a flat file-order list (`ws.listThreadedComments('B2')`, or `(row, col)`, lists only the thread at that cell, and `[]` when it has none; Python `list_threaded_comments(cell=None)`): each thread opener is followed by its replies. A `ThreadedComment` carries its `id` (a GUID string in braces), anchor `cell` (a zero-based `CellAddress`), `personId`, `created` timestamp (a `CivilTime`, Python `datetime`; `null` when the file has none or it cannot be parsed, and the hundredths of a second are dropped), `text`, `parentId` (empty on an opener), `done` state, and `mentions` spans (UTF-16 code units in JavaScript, code points in Python). Offsets count a line break as one character; the `.xlsx` file counts it as two, and a load and a save convert between the two, so a mention after a line break keeps its place. `wb.listPeople()` reads the workbook person list and `wb.addPerson(person)` adds one (`id` and `displayName` are required, `userId` and `providerId` default to `""`). `ws.addThreadedComment(comment)` takes `created` as a `CivilTime` (read as UTC), a `Date` (read through its UTC getters) or `null` (the pinned clock, else now; Python converts an aware `datetime` to UTC and reads a naive `datetime` or a `date` as UTC), and `cell` as a `CellAddress` or an A1 cell (A1 when omitted); it opens a thread at `cell` when `parentId` is empty or omitted and adds a reply otherwise, ignoring `cell`; `ws.updateThreadedComment(id, patch)` changes the `text`, the `mentions` or the resolved state (`done`, accepted on a thread's opening comment only), and `ws.removeThreadedComment(id)` removes a comment. Removing an opener removes its whole thread. `wb.removePerson(id)` throws `StatusCode.InvalidArgument` while a comment or mention still names that person, and `StatusCode.NotFound` for an unknown id.

Each thread keeps Excel's legacy note stub synchronized. Saving `.xlsx` writes that note in the UI language of the profile's locale, as one plain run with CRLF line breaks, and orders a thread's replies by creation time and then id, as Excel does on save; the thread's own text is written with CRLF line breaks and its replies in the same order. The Japanese wording is measured; the other languages use the wording Excel ships for that UI language. Row and column insertions and deletions move or remove comment anchors with their cells. Classic notes remain available through `ws.getComment(row, col)`, `ws.listComments()`, and `ws.setComment(row, col, comment)`, where `comment` is `{ text, author? }` and an omitted or empty `author` means none and reads back as `null` (Python `Comment(text)`, whose `author` reads `None`); `ws.setComment(row, col, null)` removes a note (and does nothing when there is none), while an empty `text` passed to `setComment` writes an empty note. `ws.listComments()` includes notes anchored on otherwise-empty cells, and `getComment()` returns `null` (Python `None`) when no note is anchored at the cell. A note loaded from a file keeps its formatted runs, each with its own font, through a save; setting a note's text through the API replaces them with plain text.

`ws.getCommentVisible(row, col)` reports whether a note is shown without hovering (a Boolean, or `null` when no note is anchored there), and `ws.setCommentVisible(row, col, visible)` shows or hides it while keeping the note's box geometry. `setCommentVisible` throws `StatusCode.NotFound` when no note is anchored at the cell. In Python, `get_comment_visible()` returns a bool, or `None` when no note exists there, and `set_comment_visible()` raises `NotFoundError`. A resave keeps each note's box (`x:Anchor`), its visibility, and the authors table of the comments part, including authors no remaining note names. Adding, removing, or showing a note regenerates the drawing without resetting the other notes' boxes or visibility, and a box follows its note through row and column edits. Each remaining note re-emits its own original `<v:shape>` (fill, stroke, shadow, text-box style, font, size) with only its anchor, visibility, and cell patched; a new note gets the default shape.

The C calls are `fm_sheet_get_threaded_comment_count`, `fm_sheet_get_threaded_comment_at`, `fm_sheet_add_threaded_comment`, `fm_sheet_update_threaded_comment`, `fm_sheet_remove_threaded_comment`, `fm_workbook_get_person_count`, `fm_workbook_get_person_at`, `fm_workbook_add_person`, and `fm_workbook_remove_person`. WASM and Native Node use the matching camelCase methods; Python uses snake_case.

## Image bytes and drawing anchors {#drawing-anchors}

`formulon.getImageInfo(bytes)` recognizes PNG, JPEG, GIF, and BMP bytes and returns `ImageFormat` plus pixel dimensions; it reads no workbook, so it lives on the `formulon` object (Python `formulon.get_image_info(data)`).

`ws.listDrawings()` lists the handles of pictures, charts, shapes, groups, connectors, and other anchored objects; `ws.drawing(objectId)` returns one. The handle is an instance of the class its `kind` selects, and the sheet keeps one handle per object id, so every lookup returns the same object. Narrow with `ws.picture(id)`, `ws.chart(id)`, `ws.shape(id)` or `ws.slicer(id)`, or list one kind with `ws.listPictures()`, `listCharts()`, `listShapes()` or `listSlicers()`. A missing id throws `StatusCode.NotFound`; an object of another kind throws `StatusCode.InvalidArgument`.

| Member | Reads or does |
| --- | --- |
| `drawing.getDrawingProperties()` | `DrawingProperties`: `objectId`, `kind`, `name`, `description`, `hidden`, and the `anchor` (`DrawingAnchor`: `kind`, `editAs`, `fromRow`, `fromCol`, `toRow`, `toCol`, the four offsets and `widthEmu` / `heightEmu`, in EMU, English Metric Units; 12,700 per point), the same for every kind |
| `picture.getProperties()` | `PictureProperties`: `{ format, widthPx, heightPx, bytes }`, a copy of the picture's media. Fails with `StatusCode.NotFound` when the media part is missing |
| `drawing.sheet`, `objectId`, `kind` | The hosting sheet, the object's id in its drawing, and its kind. They stay readable after the object is removed |
| `drawing.name` | The object's current name, read each time |

`ws.addPicture(bytes, { name, description, hidden, anchor })` accepts a one-cell or two-cell `anchor` (`kind`, `editAs`, `fromRow`, `fromCol`, offsets, `toRow`, `toCol`, `widthEmu`, `heightEmu`; a one-cell picture when `kind` is left out) and returns the `Picture`. `bytes` is anything `load` accepts: a `Uint8Array`, an `ArrayBuffer` or another view. Existing absolute anchors can be read through `getDrawingProperties`, but this API cannot insert an absolute anchor. `editAs` (an `AnchorEditAs`; left out it is the anchor's own kind) controls how a two-cell picture follows edits. A zero width or height uses the probed pixel size in EMU. `ws.removeDrawing(objectOrId)` removes a picture, chart, shape or slicer frame, leaves the other drawing objects, and throws `StatusCode.NotFound` for an unknown id; unused media is removed when no object references it. Removing the last object of a sheet's drawing, by any removal or by a row or column delete, also removes the drawing part and the sheet's link to it, as Excel does. One-cell and two-cell picture anchors update with row and column insertions and deletions. A row or column delete that covers every row, or every column, of an object that moves and sizes with cells removes the object, as Excel does, together with any part only it used; this applies to pictures, charts, shapes, connectors, groups, form controls and OLE objects, in `.xlsx` and `.xlsb`. Once an object is removed, every member of its handle but `sheet`, `objectId` and `kind` throws `StatusCode.NotFound`.

`update(patch)` is one member of every drawing handle (`Picture`, `Chart`, `Shape`, `Slicer`). Its keys are `name`, `description` (`null` or an empty string removes it), `hidden` and `anchor`; a key left out is unchanged, and no other key accepts `null`. The anchor merges per key: an omitted key keeps the current value and an omitted `kind` keeps the object's kind, while a given `kind` converts the anchor. A `to*` key on a one-cell anchor, or a size on a two-cell one, throws `StatusCode.InvalidArgument`. The anchor `getDrawingProperties()` reads can be passed back unchanged: a two-cell anchor takes its box and ignores the size, a one-cell anchor takes the size. A slicer's name ties the drawing frame to the slicer parts, so `slicer.update({ name })` throws `StatusCode.PreconditionFailed`. `Shape.update` and `Slicer.update` also take their own keys, and apply the common keys first. `setZOrder(index)` and `snapshot()` are members of `Picture`, `Chart` and `Shape`, and a `Slicer` has `setZOrder`; a slicer has no `snapshot`. Python's `update(name=, description=, hidden=, anchor=)` takes the anchor as a `DrawingAnchorInput`, as in `picture.update(anchor=DrawingAnchorInput(from_row=2, from_col=0))`. `setZOrder(index)` moves the object to an index of `ws.listDrawings()`, where `0` is the back and the last index is the top. `snapshot()` captures an opaque, versioned byte string containing the object's list position, element, relationships, and media or chart parts. `ws.restoreDrawing(bytes)` replaces the object with the same id at its recorded position and returns its handle, or accepts `{ assignNewId: true }` (Python `assign_new_id=True`) to add a copy on top with a fresh id. A snapshot can be restored into another sheet. Parsed drawings are required, which includes drawings loaded from XLSB; a retained XLSB drawing the reader cannot lift reports `StatusCode.IoDrawingUnparseable`.

The C calls are `fm_get_image_info`, `fm_sheet_get_drawing_object_count`, `fm_sheet_get_drawing_object_at`, `fm_sheet_get_picture`, `fm_sheet_add_picture`, `fm_sheet_remove_drawing`, `fm_sheet_update_drawing`, `fm_sheet_set_drawing_z_order`, `fm_sheet_snapshot_drawing`, and `fm_sheet_restore_drawing`; they take the sheet index and object id that a handle carries. The renderer and hit testing remain outside this API.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='), c => c.charCodeAt(0))

console.log(formulon.getImageInfo(png)) // { format: 1, widthPx: 1, heightPx: 1 }
const picture = ws.addPicture(png, { name: 'dot', anchor: { fromRow: 0, fromCol: 0 } })
console.log(picture.getProperties().bytes.length) // 68
const snapshot = picture.snapshot()
picture.update({ anchor: { fromRow: 2 } }) // other anchor keys are kept
console.log(picture.getDrawingProperties().anchor.fromRow) // 2
ws.removeDrawing(picture)
const restored = ws.restoreDrawing(snapshot) // same id, recorded position
console.log(restored.objectId === picture.objectId, restored.getDrawingProperties().anchor.fromRow) // true 0
const copy = ws.restoreDrawing(snapshot, { assignNewId: true }) // a new object on top
console.log(copy.objectId === restored.objectId, ws.listDrawings().length) // false 2
```

```python run [Python]
import formulon
from formulon import DrawingAnchorInput, DrawingPlacementInput, Workbook

png = bytes.fromhex('89504e470d0a1a0a0000000d4948445200000001000000010804000000b51c0c020000000b4944415478da6364f80f00010501012718e3660000000049454e44ae426082')
with Workbook.create_default() as wb:
    ws = wb[0]
    print(formulon.get_image_info(png))  # ImageInfo(format=<ImageFormat.PNG: 1>, width_px=1, height_px=1)
    picture = ws.add_picture(png, DrawingPlacementInput(name='dot', anchor=DrawingAnchorInput(from_row=0, from_col=0)))
    print(len(picture.get_properties().bytes))  # 68
    snapshot = picture.snapshot()
    picture.update(anchor=DrawingAnchorInput(from_row=2))  # other anchor keys are kept
    print(picture.get_drawing_properties().anchor.from_row)  # 2
    ws.remove_drawing(picture)
    restored = ws.restore_drawing(snapshot)  # same id, recorded position
    print(restored.object_id == picture.object_id, restored.get_drawing_properties().anchor.from_row)  # True 0
    copy = ws.restore_drawing(snapshot, assign_new_id=True)  # a new object on top
    print(copy.object_id == restored.object_id, len(ws.list_drawings()))  # False 2
```

:::

Pictures, charts, and shapes are written to XLSB as a sheet drawing. A drawing that also holds slicer frames, SmartArt, or other non-chart graphic frames is not linked. Notes, their drawing, threaded comments and persons are written for each sheet and read back on load, and a note's formatted runs keep their fonts. A note without a revision id gets the one Excel assigns, built from the sheet's tab position and the note's place among that sheet's notes. A note created through the API has no revision id; editing a loaded note keeps its id. `deferredFeatureCount` on the `wb.saveWithDiagnostics(WorkbookFormat.Xlsb)` result (Python `save_with_diagnostics(format=...)`, `deferred_feature_count`) reports these omissions; an unlinked drawing counts once per sheet, not once per picture. A drawing loaded from XLSB is listed and editable like an XLSX drawing; one the reader cannot lift is retained verbatim and passes through on save. See [File formats](/workbook/file-formats) for the full boundary. Legacy note text and regenerated comment VML geometry approximate Excel.

### Pictures in cells {#pictures-in-cells}

A picture placed in a cell, as Excel's Place in Cell does, is an attribute of the cell rather than a value. `ws.getCellPicture(row, col)` (or an A1 address) returns a `CellPicture`, the `PictureProperties` of the image (`format`, `widthPx`, `heightPx` and `bytes`) plus `altText`, or `null` when the cell has no picture; a picture loaded from a file reads back too, including one a formula produced. `ws.setCellPicture(row, col, { bytes, altText? })` places one and `ws.setCellPicture(row, col, null)` removes it and empties the cell. Placing a picture writes the cell as `#VALUE!` like any other value write, so it is refused in a cell of an array formula's range, can block a spill, and marks dependent formulas for recalculation. PNG and JPEG are stored as given, and bytes identical to a picture already in the workbook share its image; another format or empty bytes fail with `StatusCode.IoImageUnsupported`, a picture over 32 MiB with `StatusCode.SecurityResourceLimit`, and an empty `altText` with `StatusCode.InvalidArgument` (pass `null` for none); a refused call leaves the cell as it was. Python spells them `get_cell_picture()` and `set_cell_picture()`, takes a `CellPictureInput(bytes, alt_text=None)`, a `CellPicture` read back, or `None`, and names the fields `bytes`, `alt_text`, `format`, `width_px` and `height_px`. In a formula, a picture cell evaluates as its cached `#VALUE!`, where Excel returns the picture from `=A1` and 128 from `TYPE` ([Differences that remain](/compatibility/edge-cases#differences-that-remain)).

## Drawing shapes

`ws.listShapes()` lists the handles of the `xdr:sp` shapes and text boxes, `xdr:cxnSp` lines and connectors, and `xdr:grpSp` groups of a sheet's drawing in z-order, back first; the children of a group are not listed. `shape.getProperties()` returns `ShapeProperties`: `objectId`, `kind` (`DrawingObjectKind`), `presetGeometry` (`null` for custom geometry or a group), `text` (paragraphs joined with `\n`), `textBox`, `fill` (a `ChartFill`) and `line` (a `ChartLine`, with `widthPt`), each `null` when the shape has no fill or outline of its own, so it draws its style's, and `rotationDeg`. Each carries a `color`, `transparencyPct` and an explicit `none`; `other` is `true` for a paint the record cannot state (gradient, pattern or picture), which is read only. The name, description, visibility and anchor are read with `getDrawingProperties()`, as for every kind.

`ws.addShape(spec)` appends a shape on top and returns its `Shape` handle; a sheet without a drawing gets one, and existing drawing content is kept. `shape.update(patch)` applies only the keys `patch` names and keeps the rest of the shape's XML; it takes the shape keys (`presetGeometry`, `text`, `textBox`, `fill`, `line`, `rotationDeg`) and the common keys of `update`, which apply first. `fill` and `line` are the chart paint patches (`{ color, transparencyPct, none }`, and `widthPt` and `dash` for a line) and merge as a chart series' do. `ws.removeDrawing(shape)` removes a shape, connector, or group with its children. A key left out of an update is not applied. `fill: null` or `line: null` removes the shape's own fill or outline, and no other key accepts `null`. An unknown key throws `TypeError`; `objectId` and `kind` are ignored, so a value read from `getProperties()` can be passed straight back. An insert takes the common keys of `DrawingPlacementInput` (`name`, `description`, `hidden`, `anchor`); its `anchor` is two-cell unless `kind` says otherwise, needs a `to*` box or a non-zero size, and is never absolute. `presetGeometry` defaults to `rect` and `name` to `Shape <id>`; a `presetGeometry` that names a line or connector geometry makes a connector, which holds no text, and a straight connector may have a zero width or height. An omitted or `null` `fill` or `line` leaves the shape drawing its style's paint; `none: true` writes an explicit no-fill or no-line. Shapes the record cannot express are listed with `other` paint or empty fields and pass through a save unchanged. Shapes follow row and column edits as pictures do.

::: code-group

```js run [JavaScript]
import createFormulon from '@libraz/formulon'

const formulon = await createFormulon()
using wb = formulon.Workbook.createDefault()
const ws = wb.sheet(0)
const shape = ws.addShape({
  anchor: { fromRow: 1, fromCol: 1, toRow: 4, toCol: 4 },
  presetGeometry: 'roundRect',
  text: 'Review',
  fill: { color: '#FFF2CC' },
})
shape.update({ text: 'Approved', rotationDeg: 0 })
const props = shape.getProperties()
console.log(props.text, props.fill.color.argb.toString(16)) // Approved fffff2cc
```

```python run [Python]
from formulon import ChartFill, DrawingAnchorInput, ShapeInput, Workbook

with Workbook.create_default() as wb:
    ws = wb[0]
    shape = ws.add_shape(ShapeInput(
        anchor=DrawingAnchorInput(from_row=1, from_col=1, to_row=4, to_col=4),
        preset_geometry="roundRect",
        text="Review",
        fill=ChartFill(color="#FFF2CC"),
    ))
    shape.update(text="Approved", rotation_deg=0)
    props = shape.get_properties()
    print(props.text, hex(props.fill.color.argb))  # Approved 0xfffff2cc
```

:::

A shape colour is a `'#RRGGBB'` string or a `Color` on input and a `Color` on read, and a key left out of an update is unchanged.

Python takes a `ShapeInput` in `add_shape()` and keyword arguments in `shape.update()` (`preset_geometry`, `fill`, `line`, `anchor`, and so on; they default to `UNCHANGED`, and `fill=None` removes the shape's own fill), and `list_shapes()` returns a list of `Shape` handles; `shape.get_properties()` returns `ShapeProperties`. The C calls are `fm_sheet_get_drawing_object_count` and `_at` (the enumerators for every kind), `fm_sheet_get_shape`, `fm_sheet_add_shape` (an `fm_shape_spec_t` with an embedded `fm_drawing_anchor_t`), `fm_sheet_update_shape` (an `fm_shape_patch_t`), `fm_sheet_update_drawing` for the common fields, and `fm_sheet_remove_drawing`, with the `fm_shape_info_t` record.

## Table slicers

`ws.listSlicers()` lists the handles of the table slicers a sheet hosts; `slicer.getProperties()` returns `SlicerProperties` with the slicer's `caption`, slicer cache (`cacheName`), `tableName` and `columnName`, `styleName` (`null` without a style), `columnCount`, `rowHeightPt` (points), `sortOrder` (`SlicerSortOrder`), `crossFilter` (`SlicerCrossFilter`), and `objectId`, the id of its frame in the sheet's drawing; the name and anchor are read with `getDrawingProperties()`. A slicer is addressed by that `objectId`: `ws.slicer(objectId)` returns the handle. The selection itself lives in the table's AutoFilter, not in the slicer. Slicers over a pivot cache pass through a save untouched and are not listed.

`ws.addSlicer(table, column, spec)` creates a slicer over a column of a table (a `Table`, a table name or a workbook-wide table index; see `wb.listTables()`) and returns its `Slicer` handle; `column` is a 0-based position or the column's name, matched case-insensitively, and the table may live on another sheet. It writes the slicer and cache parts, relationships, content types, the `Slicer_*` defined name, and the drawing frame. The spec needs a two-cell `anchor` (`fromRow`, `fromCol`, `toRow` and `toCol`, or a non-zero size; the offsets default to 0) and defaults `name` and `caption` to the column name, `rowHeightPt` to 19 points, and `columnCount` to 1. `slicer.update(patch)` changes the caption, `styleName` (`null` removes it), item columns (`columnCount`), row height (`rowHeightPt`), sort order and cross filter, and takes the common keys of `update` (`description`, `hidden`, `anchor`); the name cannot be updated, and an `objectId`, `cacheName`, `tableName` or `columnName` key in the patch is ignored so a `getProperties()` record can be passed back. An unknown key throws `TypeError`, and so does `null` for any key but `styleName` and `description`; an empty `styleName` throws `StatusCode.InvalidArgument`. `ws.removeDrawing(slicer)` removes the slicer with its frame, removes its cache once no slicer uses it, and drops the sheet's drawing when the slicer was its last object. Removing a table or a sheet, or deleting the rows or columns under a slicer's frame, removes the slicers bound to it the same way. A loaded slicer survives a resave with all its parts, and its frame moves with row and column edits.

Table slicers loaded from an `.xlsx` source are not written to `.xlsb` and are counted in `deferredFeatureCount`. Python uses `list_slicers()`, `add_slicer(table, column, SlicerInput(...))` (the `anchor` is a required `DrawingAnchorInput`), `slicer.update()`, and `remove_drawing()`. The C calls are `fm_sheet_get_slicer`, `fm_sheet_add_slicer` (an `fm_slicer_spec_t`), `fm_sheet_update_slicer` (an `fm_slicer_patch_t`), and `fm_sheet_remove_drawing`, with `fm_slicer_info_t` for the read record; the slicers are enumerated with `fm_sheet_get_drawing_object_count` and `_at`.

## Sparkline groups

`ws.listSparklineGroups()` lists the `x14:sparklineGroups` of a sheet's worksheet extension list in document order. A `SparklineGroup` carries its `type` (`SparklineType`: `Line`, `Column`, `Stacked`), the series, negative, axis, marker, first, last, high, and low colours, the matching `markers`, `high`, `low`, `first`, `last`, and `negative` toggles, `displayXAxis`, `displayHidden`, the axis scaling (`minAxisType`, `maxAxisType`, `manualMin`, `manualMax`), the date axis (`dateAxis`, `dateAxisRange`), `lineWidthPt` (the line width in points), `emptyCellsAs` (a `BlanksAs`: `Zero`, `Gap` or `Span`; an absent attribute reads as `Zero`), and its `sparklines`. Each `Sparkline` is a data `source` (a `SheetRect`, or `null` when the stored range text does not parse, in which case the stored text is kept for a round trip) and the `location` cell (a `CellAddress`) that shows it. On input `source` is a `SheetRect` or a sheet-qualified A1 range (an unqualified one resolves on the receiving sheet) and `location` a `CellAddress` or an A1 cell. `dateAxisRange` is a `SheetRect`, `null` when the group has none or its stored text does not parse; input takes a `SheetRect`, an A1 range or `null`. `addSparklineGroup` and `updateSparklineGroup` refuse a `source` or `dateAxisRange` that is not one reference or defined name (a union, a structured reference, an expression, a sheet-qualified `#REF!`) with `StatusCode.InvalidArgument`, as Excel refuses a workbook holding one. A 3-D or cross-workbook range is accepted, and `#REF!` is stored as a sparkline without a source. A colour whose `kind` is `ColorKind.None` is absent, and `manualMin` / `manualMax` are `null` when the bound is not set.

`ws.addSparklineGroup(spec)` appends a group and returns its id (a `SparklineGroupId`); `spec.sparklines` must hold at least one sparkline, and any other field left out takes the default of a new line group. `ws.updateSparklineGroup(group, patch)` is a partial update (`group` is an id or a position): a key left out keeps its value, `null` clears `manualMin`, `manualMax`, `dateAxisRange` and the eight colours (no other key accepts it; it is a `TypeError`), and a record from `listSparklineGroups()` can be passed back. It rewrites the modelled attributes, colours, and date range, and keeps the group's unmodelled attributes and children (`uid`, unknown extensions). `rightToLeft` plots the group's first point at the right edge and is read from and written to `.xlsx` and `.xlsb`. A `spec.sparklines` replaces the group's sparklines and must not be empty; leaving it out keeps them. `ws.removeSparklineGroup(group)` removes a group. A group's `id` is opaque and stays valid while the workbook is open, whatever is added or removed or whichever rows move; it is assigned again on load. A number is a position and shifts when a group is added or removed; an unknown id throws `StatusCode.NotFound`. Python uses `list_sparkline_groups()`, `add_sparkline_group()`, `update_sparkline_group()` (keyword-only, defaulting to `UNCHANGED`), and `remove_sparkline_group()`; the C calls are `fm_sheet_get_sparkline_group_count`, `fm_sheet_get_sparkline_group_at`, `fm_sheet_get_sparkline_group` (by id), `fm_sheet_get_sparkline_at`, `fm_sheet_add_sparkline_group`, `fm_sheet_update_sparkline_group` (its `items` argument replaces the sparklines, and `NULL` keeps them), and `fm_sheet_remove_sparkline_group`. A sparkline `source` and a group's `dateAxisRange` are one reference or defined name, as in Excel: a 3-D span, another workbook's range and `#REF!` are accepted, and a union, a structured reference or an expression fails with `StatusCode.InvalidArgument`. `null`, empty text and `#REF!` store a sparkline without a source. Sparkline groups are written to `.xlsb`; a group loaded from `.xlsx` whose source is one Excel cannot store there fails the save with `StatusCode.IoFeatureNotWritable`.
