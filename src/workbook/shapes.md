---
description: Draw and edit shapes, text boxes and connectors on a worksheet.
---

# Shapes {#drawing-shapes}

A shape, text box, connector or group is a worksheet object that sits beside pictures and charts without holding cell values. This page covers its handle and members; the shared drawing members and image bytes are in [Images and drawings](/workbook/images).

<CellFeatureDemo feature="shapes-sparklines" />

## What you can do

- List the shapes, text boxes, connectors and groups on a sheet: [Reading shapes](#reading-shapes).
- Read the fill, outline and font a shape is drawn with: [Effective style](#effective-style).
- Add, update and remove a shape: [Adding a shape](#adding-a-shape), [Updating a shape](#updating-a-shape), [Removing a shape](#removing-a-shape).

## Reading shapes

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
| `textAnchor`, `textAlign` | The vertical position of the text and the alignment of the first paragraph |
| `textInsetLeftPt`, `textInsetTopPt`, `textInsetRightPt`, `textInsetBottomPt` | The text insets in points |
| `fontSizePt`, `fontColor` | The character size and colour of the first run |
| `startConnection`, `endConnection` | The connector glue |

The rotation reads as stored, so 360 reads 360 and -90 reads -90. Excel's Flip command toggles a flip flag and sets the rotation to (360 − r) mod 360.

`adjustValues` maps each adjust guide the shape states, such as `adj`, to its raw DrawingML value, and is `{}` when there are none. It lists only the guides the preset defines, once each, so it shows what a save keeps; a save leaves out any other guide.

`textVert` is a `ShapeTextVert` (`Horz`, `Vert`, `Vert270`, `EaVert`, `WordArtVert`, `WordArtVertRtl`, `MongolianVert`), or `null` when the shape states none and Excel draws the text horizontally.

The text-frame fields read `null` when the shape states none, and Excel then draws its default:

| Field | Values | Drawn when `null` |
| --- | --- | --- |
| `textAnchor` | A `ShapeTextAnchor` (`Top`, `Center`, `Bottom`, `Justify`, `Distributed`) | Top |
| `textAlign` | A `ShapeTextAlign` (`Left`, `Center`, `Right`, `Justify`, `Distributed`, `JustifyLow`, `ThaiDistributed`) | Left |
| `textInsetLeftPt`, `textInsetRightPt` | Points | 7.2 |
| `textInsetTopPt`, `textInsetBottomPt` | Points | 3.6 |
| `fontSizePt` | Points | 11 |
| `fontColor` | A `DrawingColor` | The style's colour |

`fontSizePt` and `fontColor` come from the first run, or from the paragraph mark when the first paragraph has no run. `fontColor` is also `null` for text filled with something other than a solid colour. A connector or group reads `null` for every text-frame field, as do `textAnchor` and `textAlign` for a token the enum does not hold.

On a connector, `startConnection` and `endConnection` are `{ objectId, siteIndex }`: the shape in the same drawing that end is glued to and its connection site, counted from 0. A free end, or any other kind of object, reads `null`.

The fill and line are the [chart paint records](/workbook/charts#paint): a `color` that reads as a `DrawingColor` with its transforms and the colour Excel renders, `transparencyPct`, an explicit `none`, and line ends on a line. `other` is `true` for a paint the record cannot state (gradient, pattern or picture), which is read only.

The name, description, visibility and anchor are read with `getDrawingProperties()`, as for every kind.

### Effective style

`fill` and `line` in `ShapeProperties` are the shape's own paint, so an inserted shape that draws its style's paint reads `null` for both. `shape.getEffectiveStyle()` returns `ShapeEffectiveStyle`, what the shape is drawn with after its style references are resolved against the workbook's current theme. None of its members reads as unstated.

| Field | Meaning |
| --- | --- |
| `fill` | A `ChartFill`: `none: true` for no fill, `other: true` for a gradient, pattern, picture or group fill, else a solid colour |
| `line` | A `ChartLine` with its width (0.75 pt when neither the shape nor its style states one), dash and ends; `widthPt` is `null` when `none` is `true` |
| `fontScheme` | The font scheme the style references; `FontScheme.None` without a style font |
| `fontColor` | The first run's solid colour, else the style's font colour, else black |
| `fontSizePt` | The first run's size, else 11 |

A theme without a format scheme is resolved against Excel's default one. `getEffectiveStyle()` returns `null` for a group, or when the object no longer exists.

## Adding a shape

`ws.addShape(spec)` appends a shape on top and returns its `Shape` handle. A sheet without a drawing gets one, and existing drawing content is kept.

An insert takes the common keys of `DrawingPlacementInput` (`name`, `description`, `hidden`, `anchor`). Its `anchor` is two-cell unless `kind` says otherwise, needs a `to*` box or a non-zero size, and is never absolute. Defaults:

| Key | Default or rule |
| --- | --- |
| `presetGeometry` | `rect` |
| `name` | The locale's word for the shape and the object id less one, as in [Default names](#default-names) |
| `fill`, `line` | An omitted or `null` value leaves the shape drawing its style's paint; `none: true` writes an explicit no-fill or no-line |

A `presetGeometry` that names a line or connector geometry makes a connector, which holds no text, and a straight connector may have a zero width or height.

### What an insert writes

An inserted shape is the shape Excel's Insert command produces. It carries a style reference and Excel's default text body, whose paragraph mark takes its language from the workbook profile's locale. A connector has no text body.

| Shape | Style |
| --- | --- |
| A closed preset, such as `rect` or `roundRect` | The theme's accent fill, a darker outline and light text |
| An open preset (`arc`, the bracket and brace presets) | An outline only, with dark text |
| A connector | The accent outline |
| A text box | A plain style, with a white fill and a grey outline of its own; `textVert` reads `Horz` |

The style is written even when `fill` or `line` is given, and a stated fill or line replaces that member only: a shape inserted with a fill and no line draws the style's line. To draw nothing, pass `fill: { none: true }` or `line: { none: true }`. Loaded shapes, and shapes inserted by an earlier version, keep what they had.

The text-frame keys of [Updating a shape](#updating-a-shape) can also be given on an insert. An omitted key, or `null`, states none.

### Default names

A shape inserted without a `name` is named with the word Excel uses for it in the workbook profile's locale, a space, and the object id less one. This covers text boxes, connectors and every preset of Excel's Shapes gallery. On the default profile:

| Shape | First name in a new sheet |
| --- | --- |
| `rect` | `Rectangle 1` |
| `ellipse` | `Oval 1` |
| A text box | `TextBox 1` |
| `straightConnector1` | `Straight Arrow Connector 1` |

On a Japanese profile the rectangle is `正方形/長方形 1`. The `win-*` and `mac-*` profiles of a locale use the same word. Presets outside the gallery, such as the action buttons and gears, keep `Shape <id>` with the id unchanged. A stated `name` is kept as given.

Pasting or duplicating a shape whose name is still a default one gives the copy the word with its own number, as Excel does, including shapes in workbooks saved by Excel. A name of the form `Shape <id>` is copied as it is.

The words are confirmed against Excel for Mac in Japanese, English and German; in other locales, and on the Windows profiles, an individual word may differ from Excel's.

Shapes the record cannot express are listed with `other` paint or empty fields and pass through a save unchanged. Shapes follow row and column edits as pictures do.

## Updating a shape

`shape.update(patch)` applies only the keys `patch` names and keeps the rest of the shape's XML. It takes the shape keys (`presetGeometry`, `text`, `textBox`, `fill`, `line`, `rotationDeg`, `flipH`, `flipV`, `adjustValues`, `textVert`, and the text-frame keys `textAnchor`, `textAlign`, `textInsetLeftPt`, `textInsetTopPt`, `textInsetRightPt`, `textInsetBottomPt`, `fontSizePt`, `fontColor`) and the common keys of `update`, which apply first.

| Key | Effect |
| --- | --- |
| `rotationDeg` | Stored as given to 1/60000 degree; `0` removes it |
| `flipH`, `flipV` | `false` removes the flip |
| `textVert` | Sets the text direction; `null` removes it |
| `fill`, `line` | The chart paint patches (`{ color, transparencyPct, none }`, and `widthPt`, `dash`, `headEnd` and `tailEnd` for a line), merged as a chart series' are; `null` removes the shape's own fill or outline |
| `adjustValues` | Merges by guide name, as below |
| `textAnchor` | A `ShapeTextAnchor` |
| `textAlign` | A `ShapeTextAlign`, written to every paragraph |
| `textInsetLeftPt` … `textInsetBottomPt` | Any finite number of points, negative included, whose rounding to EMU fits an int32 |
| `fontSizePt` | 1 to 4000 points, to a hundredth of a point, written to every run and to the paragraph marks that exist |
| `fontColor` | A colour string, a `Color` or a `DrawingColorInput`, written to every run and to the paragraph marks that exist; a `DrawingColor` read from a shape passes as is |

A `rotationDeg` that is not finite or lies beyond about ±35791 degrees throws `StatusCode.InvalidArgument`. So does a text-frame value outside the ranges above, a `textAnchor` or `textAlign` outside its enum, and an indexed or automatic `fontColor`.

A key left out of an update is not applied. `fill: null` or `line: null` removes the shape's own fill or outline, `textVert: null` removes the direction, `null` on a text-frame key removes it so Excel's default is drawn, and no other key accepts `null`. An unknown key throws `TypeError`. `objectId`, `kind`, `startConnection` and `endConnection` are ignored.

### Text updates

- A shape that gets its first text takes Excel's default text body.
- Replacing the text keeps the formatting of the last paragraph mark.
- A `text`, `textBox`, `textVert` or text-frame key equal to what `getProperties()` reads for it writes nothing. Passing a shape's properties straight back, `shape.update(shape.getProperties())`, leaves any shape unchanged, including the runs of a loaded shape.
- A connector or group accepts such an unchanged key and refuses a text key that differs from what it reads with `StatusCode.InvalidArgument`.

## Adjust values

`adjustValues` merges by guide name: a number sets the guide, `null` removes it so the preset's default applies, and a guide it does not name is kept. A `presetGeometry` change drops every guide, and the patch's `adjustValues` apply after it.

On an insert or an update, these cases fail:

| Condition | Result |
| --- | --- |
| A malformed guide name | `StatusCode.InvalidArgument` |
| A name the shape's preset does not define (any name on a preset without adjust guides, such as `rect`) | `StatusCode.InvalidArgument` |
| A shape without preset geometry | `StatusCode.InvalidArgument` |
| More than 64 guides | `StatusCode.SecurityResourceLimit` |

The name checks exist because Excel refuses to open a file that names such a guide.

## Connectors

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

## Removing a shape

`ws.removeDrawing(shape)` removes a shape, connector, or group with its children.

## Example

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
shape.update({ text: 'Approved', rotationDeg: 0, fontSizePt: 14 })
const props = shape.getProperties()
console.log(shape.getDrawingProperties().name) // Rounded Rectangle 1
console.log(props.text, props.fill.color.base.argb.toString(16), props.fontSizePt) // Approved fffff2cc 14
console.log(props.line, shape.getEffectiveStyle().line.widthPt) // null 1.5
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
    shape.update(text="Approved", rotation_deg=0, font_size_pt=14)
    props = shape.get_properties()
    print(shape.get_drawing_properties().name)  # Rounded Rectangle 1
    print(props.text, hex(props.fill.color.base.argb), props.font_size_pt)  # Approved 0xfffff2cc 14.0
    print(props.line, shape.get_effective_style().line.width_pt)  # None 1.5
```

:::

## Shape colours

A shape colour takes the inputs a chart colour does, a `'#RRGGBB'` string, a `Color` or a base with transforms, and reads back as a `DrawingColor`; a key left out of an update is unchanged.

## Shape bindings

Python takes a `ShapeInput` in `add_shape()` and keyword arguments in `shape.update()` (`preset_geometry`, `fill`, `line`, `adjust_values`, `text_vert`, `text_anchor`, `text_align`, `text_inset_left_pt` … `text_inset_bottom_pt`, `font_size_pt`, `font_color`, `anchor`, and so on). The keyword arguments default to `UNCHANGED`, and `fill=None` removes the shape's own fill. `ChartFill(none=True)` and `ChartLine(none=True)` draw no fill or no line. The enums are `ShapeTextAnchor` (`TOP` …) and `ShapeTextAlign` (`LEFT` …). `list_shapes()` returns a list of `Shape` handles, `shape.get_properties()` returns `ShapeProperties`, and `shape.get_effective_style()` returns `ShapeEffectiveStyle`, or `None` for a group or a removed object.

The C calls are:

- `fm_sheet_get_drawing_object_count` and `_at`, the enumerators for every kind
- `fm_sheet_get_shape`
- `fm_sheet_add_shape`, with an `fm_shape_spec_t` that embeds an `fm_drawing_anchor_t`
- `fm_sheet_update_shape`, with an `fm_shape_patch_t`
- `fm_sheet_get_shape_effective_style`, which fills an `fm_shape_effective_style_info_t`
- `fm_sheet_update_drawing` for the common fields
- `fm_sheet_remove_drawing`

The read record is `fm_shape_info_t`. Its text anchor and alignment are an `fm_shape_text_anchor_t` and an `fm_shape_text_align_t`, which read `FM_SHAPE_TEXT_ANCHOR_ABSENT` and `FM_SHAPE_TEXT_ALIGN_ABSENT` when the shape states none.

## Read next

- [Slicers](/workbook/slicers) — table slicers and the tables they filter.
- [Sparklines](/workbook/sparklines) — sparkline groups and their source references.
- [Images and drawings](/workbook/images) — the drawing members shared by every object kind, and image bytes.
- [Charts](/workbook/charts) — read, create, and edit charts, and resolve their series against cell values.
