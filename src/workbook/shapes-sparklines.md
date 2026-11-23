---
description: Draw and edit shapes, text boxes and connectors, create table slicers, and manage sparkline groups on a worksheet.
---

# Shapes, slicers and sparklines

A shape, a table slicer and a sparkline group are worksheet objects that sit beside pictures and charts without holding cell values. This page covers each one's handle and members; the shared drawing members and image bytes are in [Comments and images](/workbook/comments-images).

<CellFeatureDemo feature="shapes-sparklines" />

## What you can do

- List the shapes, text boxes, connectors and groups on a sheet: [Reading shapes](#reading-shapes).
- Add, update and remove a shape: [Adding a shape](#adding-a-shape), [Updating a shape](#updating-a-shape), [Removing a shape](#removing-a-shape).
- Create, update and remove table slicers: [Creating a slicer](#creating-a-slicer).
- Read sparkline groups and their source references: [Reading sparkline groups](#reading-sparkline-groups), [Source references](#source-references).
- Add, update and remove sparkline groups: [Adding, updating and removing groups](#adding-updating-and-removing-groups).

## Drawing shapes

### Reading shapes

`ws.listShapes()` lists the handles of the `xdr:sp` shapes and text boxes, `xdr:cxnSp` lines and connectors, and `xdr:grpSp` groups of a sheet's drawing in z-order, back first. The children of a group are not listed.

`shape.getProperties()` returns `ShapeProperties`:

| Field | Meaning |
| --- | --- |
| `objectId` | The object's id |
| `kind` | A `DrawingObjectKind` |
| `presetGeometry` | `null` for custom geometry or a group |
| `text` | The paragraphs joined with `\n` |
| `textBox` | The text-box state |
| `fill`, `line` | A `ChartFill` and a `ChartLine` (with `widthPt`), each `null` when the shape has no fill or outline of its own, so it draws its style's |
| `rotationDeg`, `flipH`, `flipV` | The rotation and the flips |
| `adjustValues` | The adjust guides |
| `textVert` | The text direction |
| `startConnection`, `endConnection` | The connector glue |

The rotation reads as stored, so 360 reads 360 and -90 reads -90. Excel's Flip command toggles a flip flag and sets the rotation to (360 − r) mod 360.

`adjustValues` maps each adjust guide the shape states, such as `adj`, to its raw DrawingML value, and is `{}` when there are none. It lists only the guides the preset defines, once each, so it shows what a save keeps; a save leaves out any other guide.

`textVert` is a `ShapeTextVert` (`Horz`, `Vert`, `Vert270`, `EaVert`, `WordArtVert`, `WordArtVertRtl`, `MongolianVert`), or `null` when the shape states none and Excel draws the text horizontally.

On a connector, `startConnection` and `endConnection` are `{ objectId, siteIndex }`: the shape in the same drawing that end is glued to and its connection site, counted from 0. A free end, or any other kind of object, reads `null`.

The fill and line are the [chart paint records](/workbook/charts#paint): a `color` that reads as a `DrawingColor` with its transforms and the colour Excel renders, `transparencyPct`, an explicit `none`, and line ends on a line. `other` is `true` for a paint the record cannot state (gradient, pattern or picture), which is read only.

The name, description, visibility and anchor are read with `getDrawingProperties()`, as for every kind.

### Adding a shape

`ws.addShape(spec)` appends a shape on top and returns its `Shape` handle. A sheet without a drawing gets one, and existing drawing content is kept.

An insert takes the common keys of `DrawingPlacementInput` (`name`, `description`, `hidden`, `anchor`). Its `anchor` is two-cell unless `kind` says otherwise, needs a `to*` box or a non-zero size, and is never absolute. Defaults:

| Key | Default or rule |
| --- | --- |
| `presetGeometry` | `rect` |
| `name` | `Shape <id>` |
| `fill`, `line` | An omitted or `null` value leaves the shape drawing its style's paint; `none: true` writes an explicit no-fill or no-line |

A `presetGeometry` that names a line or connector geometry makes a connector, which holds no text, and a straight connector may have a zero width or height.

Shapes the record cannot express are listed with `other` paint or empty fields and pass through a save unchanged. Shapes follow row and column edits as pictures do.

### Updating a shape

`shape.update(patch)` applies only the keys `patch` names and keeps the rest of the shape's XML. It takes the shape keys (`presetGeometry`, `text`, `textBox`, `fill`, `line`, `rotationDeg`, `flipH`, `flipV`, `adjustValues`, `textVert`) and the common keys of `update`, which apply first.

| Key | Effect |
| --- | --- |
| `rotationDeg` | Stored as given to 1/60000 degree; `0` removes it |
| `flipH`, `flipV` | `false` removes the flip |
| `textVert` | Sets the text direction; `null` removes it |
| `fill`, `line` | The chart paint patches (`{ color, transparencyPct, none }`, and `widthPt`, `dash`, `headEnd` and `tailEnd` for a line), merged as a chart series' are; `null` removes the shape's own fill or outline |
| `adjustValues` | Merges by guide name, as below |

A `rotationDeg` that is not finite or lies beyond about ±35791 degrees throws `StatusCode.InvalidArgument`.

A key left out of an update is not applied. `fill: null` or `line: null` removes the shape's own fill or outline, `textVert: null` removes the direction, and no other key accepts `null`. An unknown key throws `TypeError`. `objectId`, `kind`, `startConnection` and `endConnection` are ignored, so a value read from `getProperties()` can be passed straight back.

### Adjust values

`adjustValues` merges by guide name: a number sets the guide, `null` removes it so the preset's default applies, and a guide it does not name is kept. A `presetGeometry` change drops every guide, and the patch's `adjustValues` apply after it.

On an insert or an update, these cases fail:

| Condition | Result |
| --- | --- |
| A malformed guide name | `StatusCode.InvalidArgument` |
| A name the shape's preset does not define (any name on a preset without adjust guides, such as `rect`) | `StatusCode.InvalidArgument` |
| A shape without preset geometry | `StatusCode.InvalidArgument` |
| More than 64 guides | `StatusCode.SecurityResourceLimit` |

The name checks exist because Excel refuses to open a file that names such a guide.

### Connectors

An edit detaches or reroutes a connector as follows.

| Edit | Effect on the connector |
| --- | --- |
| A flip or rotation that changes the connector's transform, or a move of the connector | Detaches both of its ends from the shapes they were glued to, as in Excel |
| A resize that keeps the top-left corner | Keeps the connections |
| A patch that both moves and resizes | Counts as a move |
| Removing a shape, the group holding it, or the rows holding it | Detaches every connector end glued to it; the connector keeps its geometry and its other end |
| An edit that moves a connection site a connector is glued to (the position, size, rotation, flips, preset or adjust values of the shape or picture, or the anchor of its group) | Moves the connector as Excel does |

A straight connector glued at both ends is drawn again between its two sites, with its flips set by the direction.

A bent or curved connector glued at both ends is routed around the unrotated boxes of its two shapes as Excel routes it:

- The first turn comes halfway between the start point and the end's shape, or the path runs 18 pt past the shapes where it has to come back.
- A side of zero length counts as 1 pt.
- Its number of segments (2 to 5) and its adjust values follow from the directions in which the two sites leave their shapes.
- When the two shapes overlap, the route passes on the far side of both and clears only the shape it leaves or enters.
- A shape standing across the way out or the way back is gone around with a five-segment route.

An end glued to a site index past its shape's list of sites keeps its point when either shape moves, and the connector is still routed again. That end counts as leaving rightwards with no shape to go around, and the other end, when it is glued to a real site, follows that site, so an elbow such as `bentConnector4` can become a three-segment `bentConnector3`. The out-of-range index is saved as written.

A connector glued at one end moves by that end's displacement, its free end included, and keeps its preset and adjust values.

### Removing a shape

`ws.removeDrawing(shape)` removes a shape, connector, or group with its children.

`ws.addShape(spec)` appends a shape on top and returns its `Shape` handle; a sheet without a drawing gets one, and existing drawing content is kept. `shape.update(patch)` applies only the keys `patch` names and keeps the rest of the shape's XML; it takes the shape keys (`presetGeometry`, `text`, `textBox`, `fill`, `line`, `rotationDeg`, `flipH`, `flipV`, `adjustValues`, `textVert`) and the common keys of `update`, which apply first. `rotationDeg` is stored as given to 1/60000 degree and `0` removes it; a value that is not finite or lies beyond about ±35791 degrees throws `StatusCode.InvalidArgument`. `flipH: false` or `flipV: false` removes the flip. As in Excel, a flip or rotation that changes a connector's transform, or a move of the connector, detaches both of its ends from the shapes they were glued to. A resize that keeps the top-left corner keeps the connections, and a patch that both moves and resizes counts as a move. Removing a shape, the group holding it, or the rows holding it detaches every connector end glued to it; the connector keeps its geometry and its other end. An edit that moves a connection site a connector is glued to (the position, size, rotation, flips, preset or adjust values of the shape or picture, or the anchor of its group) moves the connector as Excel does. A straight connector glued at both ends is drawn again between its two sites, with its flips set by the direction. A bent or curved connector glued at both ends is routed around the unrotated boxes of its two shapes as Excel routes it: the first turn comes halfway between the start point and the end's shape, or the path runs 18 pt past the shapes where it has to come back, a side of zero length counts as 1 pt, and its number of segments (2 to 5) and its adjust values follow from the directions in which the two sites leave their shapes. When the two shapes overlap, the route passes on the far side of both and clears only the shape it leaves or enters. A shape standing across the way out or the way back is gone around with a five-segment route. An end glued to a site index past its shape's list of sites keeps its point when either shape moves, and the connector is still routed again: that end counts as leaving rightwards with no shape to go around, and the other end, when it is glued to a real site, follows that site, so an elbow such as `bentConnector4` can become a three-segment `bentConnector3`. The out-of-range index is saved as written. A connector glued at one end moves by that end's displacement, its free end included, and keeps its preset and adjust values. `adjustValues` merges by guide name: a number sets the guide, `null` removes it so the preset's default applies, and a guide it does not name is kept. A `presetGeometry` change drops every guide, and the patch's `adjustValues` apply after it. On an insert or an update, a malformed guide name, a name the shape's preset does not define (any name on a preset without adjust guides, such as `rect`), or a shape without preset geometry throws `StatusCode.InvalidArgument`, because Excel refuses to open a file that names such a guide, and more than 64 guides throw `StatusCode.SecurityResourceLimit`. `textVert` sets the text direction and `null` removes it. `fill` and `line` are the chart paint patches (`{ color, transparencyPct, none }`, and `widthPt`, `dash`, `headEnd` and `tailEnd` for a line) and merge as a chart series' do. `ws.removeDrawing(shape)` removes a shape, connector, or group with its children. A key left out of an update is not applied. `fill: null` or `line: null` removes the shape's own fill or outline, `textVert: null` removes the direction, and no other key accepts `null`. An unknown key throws `TypeError`; `objectId`, `kind`, `startConnection` and `endConnection` are ignored, so a value read from `getProperties()` can be passed straight back. An insert takes the common keys of `DrawingPlacementInput` (`name`, `description`, `hidden`, `anchor`); its `anchor` is two-cell unless `kind` says otherwise, needs a `to*` box or a non-zero size, and is never absolute. `presetGeometry` defaults to `rect` and `name` to `Shape <id>`; a `presetGeometry` that names a line or connector geometry makes a connector, which holds no text, and a straight connector may have a zero width or height. An omitted or `null` `fill` or `line` leaves the shape drawing its style's paint; `none: true` writes an explicit no-fill or no-line. Shapes the record cannot express are listed with `other` paint or empty fields and pass through a save unchanged. Shapes follow row and column edits as pictures do.

### Example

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
console.log(props.text, props.fill.color.base.argb.toString(16)) // Approved fffff2cc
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
    print(props.text, hex(props.fill.color.base.argb))  # Approved 0xfffff2cc
```

:::

### Shape colours

A shape colour takes the inputs a chart colour does, a `'#RRGGBB'` string, a `Color` or a base with transforms, and reads back as a `DrawingColor`; a key left out of an update is unchanged.

### Shape bindings

Python takes a `ShapeInput` in `add_shape()` and keyword arguments in `shape.update()` (`preset_geometry`, `fill`, `line`, `adjust_values`, `text_vert`, `anchor`, and so on). The keyword arguments default to `UNCHANGED`, and `fill=None` removes the shape's own fill. `list_shapes()` returns a list of `Shape` handles, and `shape.get_properties()` returns `ShapeProperties`.

The C calls are:

- `fm_sheet_get_drawing_object_count` and `_at`, the enumerators for every kind
- `fm_sheet_get_shape`
- `fm_sheet_add_shape`, with an `fm_shape_spec_t` that embeds an `fm_drawing_anchor_t`
- `fm_sheet_update_shape`, with an `fm_shape_patch_t`
- `fm_sheet_update_drawing` for the common fields
- `fm_sheet_remove_drawing`

The read record is `fm_shape_info_t`.

## Table slicers

### Listing slicers

`ws.listSlicers()` lists the handles of the table slicers a sheet hosts. A slicer is addressed by its `objectId`, the id of its frame in the sheet's drawing: `ws.slicer(objectId)` returns the handle.

`slicer.getProperties()` returns `SlicerProperties`:

| Field | Meaning |
| --- | --- |
| `caption` | The slicer's caption |
| `cacheName` | The slicer cache |
| `tableName`, `columnName` | The table and column |
| `styleName` | `null` without a style |
| `columnCount` | The item columns |
| `rowHeightPt` | The row height, in points |
| `sortOrder` | A `SlicerSortOrder` |
| `crossFilter` | A `SlicerCrossFilter` |
| `objectId` | The id of its frame in the sheet's drawing |

The name and anchor are read with `getDrawingProperties()`.

The selection itself lives in the table's AutoFilter, not in the slicer. Slicers over a pivot cache pass through a save untouched and are not listed.

### Creating a slicer

`ws.addSlicer(table, column, spec)` creates a slicer over a column of a table (a `Table` handle or a table name) and returns its `Slicer` handle. `column` is a 0-based position or the column's name, resolved as [names are](/workbook/names-links), and the table may live on another sheet. It writes the slicer and cache parts, relationships, content types, the `Slicer_*` defined name, and the drawing frame.

The spec needs a two-cell `anchor` (`fromRow`, `fromCol`, `toRow` and `toCol`, or a non-zero size; the offsets default to 0). Other keys default as follows:

| Key | Default |
| --- | --- |
| `name`, `caption` | The column name |
| `rowHeightPt` | 19 points |
| `columnCount` | 1 |

### Updating a slicer

`slicer.update(patch)` changes these:

| Key | Changes |
| --- | --- |
| `caption` | The caption |
| `styleName` | The style; `null` removes it |
| `columnCount` | The item columns |
| `rowHeightPt` | The row height |
| sort order, cross filter | The sort order and the cross filter |
| `description`, `hidden`, `anchor` | The common keys of `update` |

The name cannot be updated. An `objectId`, `cacheName`, `tableName` or `columnName` key in the patch is ignored so a `getProperties()` record can be passed back.

An update fails in these cases:

| Condition | Result |
| --- | --- |
| An unknown key | `TypeError` |
| `null` for any key but `styleName` and `description` | `TypeError` |
| An empty `styleName` | `StatusCode.InvalidArgument` |

### Removing a slicer

`ws.removeDrawing(slicer)` removes the slicer with its frame, removes its cache once no slicer uses it, and drops the sheet's drawing when the slicer was its last object. Removing a table or a sheet, or deleting the rows or columns under a slicer's frame, removes the slicers bound to it the same way.

A loaded slicer survives a resave with all its parts, and its frame moves with row and column edits. A frame that moves without sizing keeps its height and width: a delete covering its top moves it to the first deleted line, as Excel does, and an absolute frame stays where it is.

### Slicer saving and bindings

Table slicers loaded from an `.xlsx` source are not written to `.xlsb` and are counted in `deferredFeatureCount`.

Python uses `list_slicers()`, `add_slicer(table, column, SlicerInput(...))` (the `anchor` is a required `DrawingAnchorInput`), `slicer.update()`, and `remove_drawing()`.

The C calls are:

- `fm_sheet_get_slicer`
- `fm_sheet_add_slicer`, with an `fm_slicer_spec_t`
- `fm_sheet_update_slicer`, with an `fm_slicer_patch_t`
- `fm_sheet_remove_drawing`

The read record is `fm_slicer_info_t`. The slicers are enumerated with `fm_sheet_get_drawing_object_count` and `_at`.

## Sparkline groups

### Reading sparkline groups

`ws.listSparklineGroups()` lists the `x14:sparklineGroups` of a sheet's worksheet extension list in document order. A `SparklineGroup` carries these fields:

| Field | Meaning |
| --- | --- |
| `type` | A `SparklineType`: `Line`, `Column`, `Stacked` |
| Colours | The series, negative, axis, marker, first, last, high, and low colours |
| Toggles | The matching `markers`, `high`, `low`, `first`, `last`, and `negative` toggles |
| `displayXAxis`, `displayHidden` | Axis and hidden-cell display |
| `minAxisType`, `maxAxisType`, `manualMin`, `manualMax` | The axis scaling |
| `dateAxis`, `dateAxisRange` | The date axis |
| `lineWidthPt` | The line width in points |
| `emptyCellsAs` | A `BlanksAs`: `Zero`, `Gap` or `Span`; an absent attribute reads as `Zero` |
| `sparklines` | The group's sparklines |

A colour whose `kind` is `ColorKind.None` is absent, and `manualMin` / `manualMax` are `null` when the bound is not set.

Each `Sparkline` is a data `source` and the `location` cell that shows it. Reads and inputs differ as follows:

| Field | Read as | Input accepts |
| --- | --- | --- |
| `source` | A `SheetRect`, or `null` when the stored range text does not parse, in which case the stored text is kept for a round trip | A `SheetRect` or a sheet-qualified A1 range (an unqualified one resolves on the receiving sheet) |
| `location` | A `CellAddress` | A `CellAddress` or an A1 cell |
| `dateAxisRange` | A `SheetRect`, `null` when the group has none or its stored text does not parse | A `SheetRect`, an A1 range or `null` |

### Source references

A sparkline `source` and a group's `dateAxisRange` are one reference or defined name, as in Excel. `addSparklineGroup` and `updateSparklineGroup` treat them as follows, and Excel refuses a workbook holding a refused form:

| Input | Result |
| --- | --- |
| One reference or defined name | Accepted |
| A 3-D span, or another workbook's range | Accepted |
| `#REF!` | Accepted; stored as a sparkline without a source |
| `null` | Stores a sparkline without a source |
| A union, a structured reference, an expression, or a sheet-qualified `#REF!` | `StatusCode.InvalidArgument` |
| Empty text | `StatusCode.InvalidArgument` |

### Adding, updating and removing groups

`ws.addSparklineGroup(spec)` appends a group and returns its id (a `SparklineGroupId`). `spec.sparklines` must hold at least one sparkline, and any other field left out takes the default of a new line group.

`ws.updateSparklineGroup(group, patch)` is a partial update; `group` is an id or a position. A key left out keeps its value. `null` clears `manualMin`, `manualMax`, `dateAxisRange` and the eight colours, and no other key accepts it (it is a `TypeError`). A record from `listSparklineGroups()` can be passed back.

An update rewrites the modelled attributes, colours, and date range, and keeps the group's unmodelled attributes and children (`uid`, unknown extensions). `rightToLeft` plots the group's first point at the right edge and is read from and written to `.xlsx` and `.xlsb`. A `spec.sparklines` replaces the group's sparklines and must not be empty; leaving it out keeps them.

`ws.removeSparklineGroup(group)` removes a group.

A group's `id` is opaque and stays valid while the workbook is open, whatever is added or removed or whichever rows move; it is assigned again on load. A number is a position and shifts when a group is added or removed. An unknown id throws `StatusCode.NotFound`.

Switch a sparkline group to another type and change a shape's preset and text in the sheet below.

<CellFeatureDemo feature="sparkline-types" />

### Sparkline saving and bindings

Sparkline groups are written to `.xlsb`; a group loaded from `.xlsx` whose source is one Excel cannot store there fails the save with `StatusCode.IoFeatureNotWritable`.

Python uses `list_sparkline_groups()`, `add_sparkline_group()`, `update_sparkline_group()` (keyword-only, defaulting to `UNCHANGED`), and `remove_sparkline_group()`.

The C calls are:

- `fm_sheet_get_sparkline_group_count`
- `fm_sheet_get_sparkline_group_at`
- `fm_sheet_get_sparkline_group` (by id)
- `fm_sheet_get_sparkline_at`
- `fm_sheet_add_sparkline_group`
- `fm_sheet_update_sparkline_group`, whose `items` argument replaces the sparklines, and `NULL` keeps them
- `fm_sheet_remove_sparkline_group`

## Read next

- [Comments and images](/workbook/comments-images) — threaded comments, persons, image bytes, and drawing anchors.
- [Charts](/workbook/charts) — read, create, and edit charts, and resolve their series against cell values.
- [Tables and AutoFilter](/workbook/tables-autofilter) — the tables a slicer filters.
