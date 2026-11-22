---
description: Work with cell notes, threaded comments, and pictures in a workbook, including image bytes and drawing anchors.
---

# Comments and images

The workbook model separates cell notes, threaded discussions, people, and drawing objects, which include pictures, charts, shapes, and table slicers. This page covers notes, threaded comments and pictures; shapes, table slicers and sparkline groups are on [Shapes, slicers and sparklines](/workbook/shapes-sparklines). A drawing object is a `Drawing` handle, and `Picture`, `Chart`, `Shape` and `Slicer` are its subclasses; charts share the members below, and chart content is covered in [Charts](/workbook/charts). The APIs expose their stored metadata and media bytes; they do not render drawings.

## Threaded comments and people

`ws.listThreadedComments()` returns a flat file-order list (`ws.listThreadedComments('B2')`, or `(row, col)`, lists only the thread at that cell, and `[]` when it has none; Python `list_threaded_comments(cell=None)`): each thread opener is followed by its replies. A `ThreadedComment` carries its `id` (a GUID string in braces), anchor `cell` (a zero-based `CellAddress`), `personId`, `created` timestamp (a `CivilTime`, Python `datetime`; `null` when the file has none or it cannot be parsed, and the hundredths of a second are dropped), `text`, `parentId` (empty on an opener), `done` state, and `mentions` spans (UTF-16 code units in JavaScript, code points in Python). Offsets count a line break as one character; the `.xlsx` file counts it as two, and a load and a save convert between the two, so a mention after a line break keeps its place. `wb.listPeople()` reads the workbook person list and `wb.addPerson(person)` adds one (`displayName` is required, an omitted `id` is generated as a GUID, `userId` and `providerId` are `null` when omitted, and an empty `id` or `providerId` fails with `StatusCode.InvalidArgument`). `ws.addThreadedComment(comment)` takes `created` as a `CivilTime` (read as UTC), a `Date` (read through its UTC getters) or `null` (the pinned clock, else now; Python converts an aware `datetime` to UTC and reads a naive `datetime` or a `date` as UTC), and `cell` as a `CellAddress` or an A1 cell (A1 when omitted); it opens a thread at `cell` when `parentId` is empty or omitted and adds a reply otherwise, ignoring `cell`; `ws.updateThreadedComment(id, patch)` changes the `text`, the `mentions` or the resolved state (`done`, accepted on a thread's opening comment only), and `ws.removeThreadedComment(id)` removes a comment. Removing an opener removes its whole thread. `wb.removePerson(id)` throws `StatusCode.InvalidArgument` while a comment or mention still names that person, and `StatusCode.NotFound` for an unknown id.

Each thread keeps Excel's legacy note stub synchronized. Saving `.xlsx` writes that note in the UI language of the profile's locale, as one plain run with CRLF line breaks, and orders a thread's replies by creation time and then id, as Excel does on save; the thread's own text is written with CRLF line breaks and its replies in the same order. The Japanese wording is measured; the other languages use the wording Excel ships for that UI language. Row and column insertions and deletions move or remove comment anchors with their cells. Classic notes remain available through `ws.getComment(row, col)`, `ws.listComments()`, and `ws.setComment(row, col, comment)`, where `comment` is `{ text, author? }` and an omitted or empty `author` means none and reads back as `null` (Python `Comment(text)`, whose `author` reads `None`); `ws.setComment(row, col, null)` removes a note (and does nothing when there is none), while an empty `text` passed to `setComment` writes an empty note. `ws.listComments()` includes notes anchored on otherwise-empty cells, and `getComment()` returns `null` (Python `None`) when no note is anchored at the cell. A note loaded from a file keeps its formatted runs, each with its own font, through a save; setting a note's text through the API replaces them with plain text.

`ws.getCommentVisible(row, col)` reports whether a note is shown without hovering (a Boolean, or `null` when no note is anchored there), and `ws.setCommentVisible(row, col, visible)` shows or hides it while keeping the note's box geometry. `setCommentVisible` throws `StatusCode.NotFound` when no note is anchored at the cell. In Python, `get_comment_visible()` returns a bool, or `None` when no note exists there, and `set_comment_visible()` raises `NotFoundError`. A resave keeps each note's box (`x:Anchor`), its visibility, and the authors table of the comments part, including authors no remaining note names. Adding, removing, or showing a note regenerates the drawing without resetting the other notes' boxes or visibility, and a box follows its note through row and column edits. Each remaining note re-emits its own original `<v:shape>` (fill, stroke, shadow, text-box style, font, size) with only its anchor, visibility, and cell patched; a new note gets the default shape.

The C calls are `fm_sheet_get_threaded_comment_count`, `fm_sheet_get_threaded_comment_at`, `fm_sheet_add_threaded_comment`, `fm_sheet_update_threaded_comment`, `fm_sheet_remove_threaded_comment`, `fm_workbook_get_person_count`, `fm_workbook_get_person_at`, `fm_workbook_add_person`, and `fm_workbook_remove_person`. WASM and Native Node use the matching camelCase methods; Python uses snake_case.

## Image bytes and drawing anchors {#drawing-anchors}

`formulon.getImageInfo(bytes)` recognizes PNG, JPEG, GIF, and BMP bytes and returns `ImageFormat` plus pixel dimensions; it reads no workbook, so it lives on the `formulon` object (Python `formulon.get_image_info(data)`).

`ws.listDrawings()` lists the handles of pictures, charts, shapes, groups, connectors, and other anchored objects; `ws.drawing(objectId)` returns one. The handle is an instance of the class its `kind` selects, and the sheet keeps one handle per object id, so every lookup returns the same object. Narrow with `ws.picture(id)`, `ws.chart(id)`, `ws.shape(id)` or `ws.slicer(id)`, or list one kind with `ws.listPictures()`, `listCharts()`, `listShapes()` or `listSlicers()`. A missing id throws `StatusCode.NotFound`; an object of another kind throws `StatusCode.InvalidArgument`.

| Member | Reads or does |
| --- | --- |
| `drawing.getDrawingProperties()` | `DrawingProperties`: `objectId`, `kind`, `name`, `description`, `hidden`, and the `anchor` (`DrawingAnchor`: `kind`, `editAs`, `fromRow`, `fromCol`, `toRow`, `toCol`, the four offsets and `widthEmu` / `heightEmu`, in EMU, English Metric Units; 12,700 per point), the same for every kind |
| `picture.getProperties()` | `PictureProperties`: `{ format, widthPx, heightPx, bytes, rotationDeg, flipH, flipV }`, a copy of the picture's media with its rotation and flips; the rotation reads as stored, so -90 reads -90. Fails with `StatusCode.NotFound` when the media part is missing |
| `drawing.sheet`, `objectId`, `kind` | The hosting sheet, the object's id in its drawing, and its kind. They stay readable after the object is removed |
| `drawing.name` | The object's current name, read each time |

`ws.addPicture(bytes, { name, description, hidden, anchor })` accepts a one-cell or two-cell `anchor` (`kind`, `editAs`, `fromRow`, `fromCol`, offsets, `toRow`, `toCol`, `widthEmu`, `heightEmu`; a one-cell picture when `kind` is left out) and returns the `Picture`. `bytes` is anything `load` accepts: a `Uint8Array`, an `ArrayBuffer` or another view. Existing absolute anchors can be read through `getDrawingProperties`, but this API cannot insert an absolute anchor. `editAs` (an `AnchorEditAs`; left out it is the anchor's own kind) controls how a two-cell picture follows edits. A zero width or height uses the probed pixel size in EMU. `ws.removeDrawing(objectOrId)` removes a picture, chart, shape or slicer frame, leaves the other drawing objects, and throws `StatusCode.NotFound` for an unknown id; unused media is removed when no object references it. Removing the last object of a sheet's drawing, by any removal or by a row or column delete, also removes the drawing part and the sheet's link to it, as Excel does. One-cell and two-cell picture anchors update with row and column insertions and deletions. A row or column delete that covers every row, or every column, of an object that moves and sizes with cells removes the object, as Excel does, together with any part only it used; this applies to pictures, charts, shapes, connectors, groups, form controls and OLE objects, in `.xlsx` and `.xlsb`. Once an object is removed, every member of its handle but `sheet`, `objectId` and `kind` throws `StatusCode.NotFound`.

<DiagramGrid :panels="[
  {
    title: 'One-cell anchor',
    regions: [
      { range: 'B2:C3', label: 'B2:C3: the extent from widthEmu and heightEmu', tone: 'outline' },
      { range: 'B2', label: 'B2: the from cell plus the offsets', tone: 'alt' }
    ],
    marks: [{ cell: 'B2', text: 'from' }]
  },
  {
    title: 'Two-cell anchor',
    regions: [
      { range: 'B2:D4', label: 'B2:D4: the box from the from to the to cell', tone: 'card' },
      { range: 'B2', label: 'B2: the from cell plus its offsets', tone: 'alt' },
      { range: 'D4', label: 'D4: the to cell plus its offsets', tone: 'alt' }
    ],
    marks: [{ cell: 'B2', text: 'from' }, { cell: 'D4', text: 'to' }]
  }
]" label="Two grids with one picture each. In the first, a one-cell anchor starts at B2 and its extent comes from widthEmu and heightEmu. In the second, a two-cell anchor runs from B2 to D4 and the cells give the box." caption="A one-cell anchor is sized by widthEmu and heightEmu, a two-cell anchor by its to cell. An absolute anchor, which has no cell corners, can be read but not inserted." />

`update(patch)` is one member of every drawing handle (`Picture`, `Chart`, `Shape`, `Slicer`). Its keys are `name`, `description` (`null` or an empty string removes it), `hidden` and `anchor`; a key left out is unchanged, and no other key accepts `null`. The anchor merges per key: an omitted key keeps the current value and an omitted `kind` keeps the object's kind, while a given `kind` converts the anchor. An object stored with an absolute anchor keeps it, whether or not the patch restates `kind: AnchorKind.Absolute`: the offsets set its position from A1 and the size its extent, in `.xlsx` and `.xlsb`, and a one-cell or two-cell `kind` converts it. A non-zero `fromRow` or `fromCol` on an absolute anchor, or an absolute `kind` on any other anchor, throws `StatusCode.InvalidArgument` and changes nothing. A `to*` key on a one-cell anchor, or a size on a two-cell one, throws `StatusCode.InvalidArgument`. The anchor `getDrawingProperties()` reads can be passed back unchanged: a two-cell anchor takes its box and ignores the size, a one-cell anchor takes the size. A slicer's name ties the drawing frame to the slicer parts, so `slicer.update({ name })` throws `StatusCode.PreconditionFailed`. `Picture.update`, `Shape.update` and `Slicer.update` also take their own keys, and apply the common keys first. A picture's own keys are `rotationDeg`, stored as given to 1/60000 degree with `0` removing it, and `flipH` and `flipV`, where `false` removes the flip; a rotation that is not finite or lies beyond about ±35791 degrees throws `StatusCode.InvalidArgument`, and a rotation change alone never moves the anchor. Python spells them `rotation_deg`, `flip_h` and `flip_v`. `setZOrder(index)` and `snapshot()` are members of `Picture`, `Chart` and `Shape`, and a `Slicer` has `setZOrder`; a slicer has no `snapshot`. Python's `update(name=, description=, hidden=, anchor=)` takes the anchor as a `DrawingAnchorInput`, as in `picture.update(anchor=DrawingAnchorInput(from_row=2, from_col=0))`. `setZOrder(index)` moves the object to an index of `ws.listDrawings()`, where `0` is the back and the last index is the top. `snapshot()` captures an opaque, versioned byte string containing the object's list position, element, relationships, and media or chart parts. `ws.restoreDrawing(bytes)` replaces the object with the same id at its recorded position and returns its handle, or accepts `{ assignNewId: true }` (Python `assign_new_id=True`) to add a copy on top with a fresh id. A snapshot can be restored into another sheet. Parsed drawings are required, which includes drawings loaded from XLSB; a retained XLSB drawing the reader cannot lift reports `StatusCode.IoDrawingUnparseable`.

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

A picture placed in a cell, as Excel's Place in Cell does, is a value of its own kind: `ValueKind.Picture` (Python `ValueKind.PICTURE`, C `FM_VALUE_KIND_PICTURE`). A tagged read returns a `PictureValue` whose `pictureId` names the picture (Python `Value.picture_id`, C `fm_value_t.u.picture_id`); `ws.getValue` and `toNative` return an `ExcelPicture` (Python `to_native`), which prints as `[picture]`. `wb.getCellPicture(pictureId)` (Python `Workbook.get_cell_picture`, C `fm_workbook_get_cell_picture`) returns the `CellPicture` of an id, or `null` when the workbook has no such picture. A `CellPicture` is the `ImageProperties` of the image (`format`, `widthPx`, `heightPx` and `bytes`) plus `altText`, which is `null` when there is none. The id belongs to one workbook and still names its picture after the last cell holding it is cleared. `ws.getCellPicture(row, col)` (or an A1 address) reads the picture of a cell directly, including one a formula produced or a spill member holds. Code that switches over every `ValueKind` needs a case for `Picture`.

`ws.setCellPicture(row, col, { bytes, altText? })` places an image, and `ws.setValue(cell, picture)` with an `ExcelPicture` or a `PictureValue` places the picture an id names, which copies a picture to another cell; an id the workbook has no picture for fails with `StatusCode.NotFound`. Either write replaces a formula in the cell. A picture in the way of a spill, or in a cell of an array formula's range other than its anchor, blocks the formula and its anchor reads `#SPILL!`. `ws.setCellPicture(row, col, null)` removes a placed picture and empties the cell; it does nothing to a formula cell or a spill member whose result is a picture. PNG and JPEG are stored as given, and bytes identical to a picture already in the workbook share its image. Another format or empty bytes fail with `StatusCode.IoImageUnsupported`, a picture over 32 MiB with `StatusCode.SecurityResourceLimit`, and `setCellPicture` on a workbook that keeps its rich values as stored ([File formats](/workbook/file-formats)) with `StatusCode.IoFeatureNotWritable`, since that layout cannot take a new picture; a refused call leaves the cell as it was. Trailing spaces of `altText` are removed, and an omitted, `null` or empty `altText` means none. Python spells the calls `get_cell_picture()` and `set_cell_picture()`, takes a `CellPictureInput(bytes, alt_text=None)`, a `CellPicture` read back, or `None`, and names the fields `bytes`, `alt_text`, `format`, `width_px` and `height_px`.

A formula that reads a picture cell returns the picture, so `=A1` over a picture cell has this kind, as does an evaluation result that contains one. `TYPE` gives 128, `ISERROR` gives `FALSE` and `COUNTA` counts the cell; a function that needs a number or text from it, as `A1&"x"` does, gives `#VALUE!`. `.xlsx` and `.xlsb` keep placed pictures and formula-result pictures, with their alt text; a picture whose media part is missing is saved as a plain `#VALUE!` cell. The remaining differences from Excel are listed under [Differences that remain](/compatibility/edge-cases#differences-that-remain).
