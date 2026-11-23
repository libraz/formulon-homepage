---
description: Work with cell notes, threaded comments, and pictures in a workbook, including image bytes and drawing anchors.
---

# Comments and images

The workbook model separates cell notes, threaded discussions, people, and drawing objects, which include pictures, charts, shapes, and table slicers. This page covers notes, threaded comments and pictures; shapes, table slicers and sparkline groups are on [Shapes, slicers and sparklines](/workbook/shapes-sparklines).

<CellFeatureDemo feature="comments" />

## What you can do

- Read threaded comments and their replies: [Reading threads](#reading-threads).
- Add, update and remove comments: [Adding, updating and removing comments](#adding-updating-and-removing-comments).
- Work with classic notes, and show or hide a note without hovering: [Notes](#notes), [Note visibility](#note-visibility).
- Add a picture to a sheet: [Adding a picture](#adding-a-picture).
- Place a picture in a cell: [Pictures in cells](#pictures-in-cells).
- Remove or update a drawing: [Removing a drawing](#removing-a-drawing), [Updating a drawing](#updating-a-drawing).

## Threaded comments and people

### Reading threads

`ws.listThreadedComments()` returns a flat file-order list: each thread opener is followed by its replies. `ws.listThreadedComments('B2')`, or `(row, col)`, lists only the thread at that cell, and `[]` when it has none. Python spells it `list_threaded_comments(cell=None)`.

A `ThreadedComment` carries these fields:

| Field | Meaning |
| --- | --- |
| `id` | A GUID string in braces |
| `cell` | The anchor, a zero-based `CellAddress` |
| `personId` | The person id |
| `created` | The timestamp, a `CivilTime` (Python `datetime`); `null` when the file has none or it cannot be parsed. The hundredths of a second are dropped |
| `text` | The comment text |
| `parentId` | Empty on an opener |
| `done` | The resolved state |
| `mentions` | The mention spans, in UTF-16 code units in JavaScript and code points in Python |

Offsets count a line break as one character. The `.xlsx` file counts it as two, and a load and a save convert between the two, so a mention after a line break keeps its place.

### Adding, updating and removing comments

`ws.addThreadedComment(comment)` opens a thread at `cell` when `parentId` is empty or omitted. Otherwise it adds a reply and ignores `cell`. Two of its keys take several forms:

| Key | Accepts |
| --- | --- |
| `created` | A `CivilTime` (read as UTC), a `Date` (read through its UTC getters) or `null` (the pinned clock, else now). Python converts an aware `datetime` to UTC and reads a naive `datetime` or a `date` as UTC |
| `cell` | A `CellAddress` or an A1 cell (A1 when omitted) |

`ws.updateThreadedComment(id, patch)` changes the `text`, the `mentions` or the resolved state. `done` is accepted on a thread's opening comment only.

`ws.removeThreadedComment(id)` removes a comment. Removing an opener removes its whole thread.

### People

`wb.listPeople()` reads the workbook person list and `wb.addPerson(person)` adds one. The person fields behave as follows:

| Field | Behavior |
| --- | --- |
| `displayName` | Required |
| `id` | An omitted `id` is generated as a GUID |
| `userId`, `providerId` | `null` when omitted |

An empty `id` or `providerId` fails with `StatusCode.InvalidArgument`.

`wb.removePerson(id)` fails in these cases:

| Condition | Result |
| --- | --- |
| A comment or mention still names the person | `StatusCode.InvalidArgument` |
| An unknown id | `StatusCode.NotFound` |

### Saving threads

Each thread keeps Excel's legacy note stub synchronized. Saving `.xlsx` writes that note in the UI language of the profile's locale, as one plain run with CRLF line breaks. A save orders a thread's replies by creation time and then id, as Excel does on save.

The thread's own text is written with CRLF line breaks and its replies in the same order. The Japanese wording is measured; the other languages use the wording Excel ships for that UI language. Row and column insertions and deletions move or remove comment anchors with their cells.

### Notes

Classic notes remain available through these members:

| Member | Does |
| --- | --- |
| `ws.getComment(row, col)` | Returns the note, or `null` (Python `None`) when no note is anchored at the cell |
| `ws.listComments()` | Lists the notes, including those anchored on otherwise-empty cells |
| `ws.setComment(row, col, comment)` | Sets a note; `comment` is `{ text, author? }` |
| `ws.setComment(row, col, null)` | Removes a note, and does nothing when there is none |

An omitted or empty `author` means none and reads back as `null`. Python spells the comment `Comment(text)`, and its `author` reads `None`. An empty `text` passed to `setComment` writes an empty note.

A note loaded from a file keeps its formatted runs, each with its own font, through a save. Setting a note's text through the API replaces them with plain text.

### Note visibility

`ws.getCommentVisible(row, col)` reports whether a note is shown without hovering. It returns a Boolean, or `null` when no note is anchored there. `ws.setCommentVisible(row, col, visible)` shows or hides the note while keeping the note's box geometry.

| Condition | JavaScript | Python |
| --- | --- | --- |
| `setCommentVisible` where no note is anchored | Throws `StatusCode.NotFound` | `set_comment_visible()` raises `NotFoundError` |
| `getCommentVisible` where no note is anchored | `null` | `get_comment_visible()` returns `None` (a bool otherwise) |

<CommentNotesDemo />

### Resaving notes

A resave keeps each note's box (`x:Anchor`), its visibility, and the authors table of the comments part, including authors no remaining note names. Adding, removing, or showing a note regenerates the drawing without resetting the other notes' boxes or visibility, and a box follows its note through row and column edits.

Each remaining note re-emits its own original `<v:shape>` (fill, stroke, shadow, text-box style, font, size) with only its anchor, visibility, and cell patched. A new note gets the default shape.

Each thread keeps Excel's legacy note stub synchronized. Saving `.xlsx` writes that note in the UI language of the profile's locale, as one plain run with CRLF line breaks, and orders a thread's replies by creation time and then id, as Excel does on save; the thread's own text is written with CRLF line breaks and its replies in the same order. The Japanese wording is measured; the other languages use the wording Excel ships for that UI language. Row and column insertions and deletions move or remove comment anchors with their cells. Classic notes remain available through `ws.getComment(row, col)`, `ws.listComments()`, and `ws.setComment(row, col, comment)`, where `comment` is `{ text, author? }` and an omitted or empty `author` means none and reads back as `null` (Python `Comment(text)`, whose `author` reads `None`); `ws.setComment(row, col, null)` removes a note (and does nothing when there is none), while an empty `text` passed to `setComment` writes an empty note. `ws.listComments()` includes notes anchored on otherwise-empty cells, and `getComment()` returns `null` (Python `None`) when no note is anchored at the cell. A note loaded from a file keeps its formatted runs, each with its own font, through a save; setting a note's text through the API replaces them with plain text.

`ws.getCommentVisible(row, col)` reports whether a note is shown without hovering (a Boolean, or `null` when no note is anchored there), and `ws.setCommentVisible(row, col, visible)` shows or hides it while keeping the note's box geometry. `setCommentVisible` throws `StatusCode.NotFound` when no note is anchored at the cell. In Python, `get_comment_visible()` returns a bool, or `None` when no note exists there, and `set_comment_visible()` raises `NotFoundError`. A resave keeps each note's box (`x:Anchor`), its visibility, and the authors table of the comments part, including authors no remaining note names. Adding, removing, or showing a note regenerates the drawing without resetting the other notes' boxes or visibility, and a box follows its note through row and column edits. Each remaining note re-emits its own original `<v:shape>` (fill, stroke, shadow, text-box style, font, size) with only its anchor, visibility, and cell patched; a new note gets the default shape.

### Threaded comment and person bindings

The C calls are `fm_sheet_get_threaded_comment_count`, `fm_sheet_get_threaded_comment_at`, `fm_sheet_add_threaded_comment`, `fm_sheet_update_threaded_comment`, `fm_sheet_remove_threaded_comment`, `fm_workbook_get_person_count`, `fm_workbook_get_person_at`, `fm_workbook_add_person`, and `fm_workbook_remove_person`. WASM and Native Node use the matching camelCase methods; Python uses snake_case.

## Image bytes and drawing anchors {#drawing-anchors}

A drawing object is a `Drawing` handle, and `Picture`, `Chart`, `Shape` and `Slicer` are its subclasses; charts share the members below, and chart content is covered in [Charts](/workbook/charts). The APIs expose their stored metadata and media bytes; they do not render drawings.

### Image information

`formulon.getImageInfo(bytes)` recognizes PNG, JPEG, GIF, and BMP bytes and returns `ImageFormat` plus pixel dimensions. It reads no workbook, so it lives on the `formulon` object (Python `formulon.get_image_info(data)`).

### Finding drawings

`ws.listDrawings()` lists the handles of pictures, charts, shapes, groups, connectors, and other anchored objects; `ws.drawing(objectId)` returns one. The handle is an instance of the class its `kind` selects, and the sheet keeps one handle per object id, so every lookup returns the same object.

To narrow to one kind:

| To | Call |
| --- | --- |
| Look up one object | `ws.picture(id)`, `ws.chart(id)`, `ws.shape(id)` or `ws.slicer(id)` |
| List one kind | `ws.listPictures()`, `listCharts()`, `listShapes()` or `listSlicers()` |

A lookup fails in these cases:

| Condition | Result |
| --- | --- |
| A missing id | `StatusCode.NotFound` |
| An object of another kind | `StatusCode.InvalidArgument` |

### Reading a drawing

| Member | Reads or does |
| --- | --- |
| `drawing.getDrawingProperties()` | `DrawingProperties`: `objectId`, `kind`, `name`, `description`, `hidden`, and the `anchor` (`DrawingAnchor`: `kind`, `editAs`, `fromRow`, `fromCol`, `toRow`, `toCol`, the four offsets and `widthEmu` / `heightEmu`, in EMU, English Metric Units; 12,700 per point), the same for every kind |
| `picture.getProperties()` | `PictureProperties`: `{ format, widthPx, heightPx, bytes, rotationDeg, flipH, flipV }`, a copy of the picture's media with its rotation and flips; the rotation reads as stored, so -90 reads -90. Fails with `StatusCode.NotFound` when the media part is missing |
| `drawing.sheet`, `objectId`, `kind` | The hosting sheet, the object's id in its drawing, and its kind. They stay readable after the object is removed |
| `drawing.name` | The object's current name, read each time |

### Adding a picture

`ws.addPicture(bytes, { name, description, hidden, anchor })` returns the `Picture`. `bytes` is anything `load` accepts: a `Uint8Array`, an `ArrayBuffer` or another view.

`anchor` is a one-cell or two-cell anchor with the keys `kind`, `editAs`, `fromRow`, `fromCol`, offsets, `toRow`, `toCol`, `widthEmu` and `heightEmu`. A one-cell picture results when `kind` is left out. Existing absolute anchors can be read through `getDrawingProperties`, but this API cannot insert an absolute anchor.

`editAs` (an `AnchorEditAs`; left out it is the anchor's own kind) controls how a two-cell picture follows edits. A zero width or height uses the probed pixel size in EMU.

<DrawingAnchorDemo />

### Removing a drawing

`ws.removeDrawing(objectOrId)` removes a picture, chart, shape or slicer frame, leaves the other drawing objects, and throws `StatusCode.NotFound` for an unknown id. Unused media is removed when no object references it.

Removing the last object of a sheet's drawing, by any removal or by a row or column delete, also removes the drawing part and the sheet's link to it, as Excel does.

One-cell and two-cell picture anchors update with row and column insertions and deletions. A row or column delete that covers every row, or every column, of an object that moves and sizes with cells removes the object, as Excel does, together with any part only it used. This applies to pictures, charts, shapes, connectors, groups, form controls and OLE objects, in `.xlsx` and `.xlsb`.

Once an object is removed, every member of its handle but `sheet`, `objectId` and `kind` throws `StatusCode.NotFound`.

### Updating a drawing

`update(patch)` is one member of every drawing handle (`Picture`, `Chart`, `Shape`, `Slicer`). Its keys are:

| Key | Effect |
| --- | --- |
| `name` | Renames the object |
| `description` | `null` or an empty string removes it |
| `hidden` | Hides or shows the object |
| `anchor` | Merges per key, as below |

A key left out is unchanged, and no other key accepts `null`.

The anchor merges per key. An omitted key keeps the current value and an omitted `kind` keeps the object's kind, while a given `kind` converts the anchor. An object stored with an absolute anchor keeps it, whether or not the patch restates `kind: AnchorKind.Absolute`. For an absolute anchor the offsets set its position from A1 and the size its extent, in `.xlsx` and `.xlsb`; a one-cell or two-cell `kind` converts it.

The anchor `getDrawingProperties()` reads can be passed back unchanged: a two-cell anchor takes its box and ignores the size, a one-cell anchor takes the size.

An update fails in these cases:

| Condition | Result |
| --- | --- |
| A non-zero `fromRow` or `fromCol` on an absolute anchor | `StatusCode.InvalidArgument`; nothing changes |
| An absolute `kind` on any other anchor | `StatusCode.InvalidArgument`; nothing changes |
| A `to*` key on a one-cell anchor | `StatusCode.InvalidArgument` |
| A size on a two-cell anchor | `StatusCode.InvalidArgument` |
| `slicer.update({ name })` | `StatusCode.PreconditionFailed`, because a slicer's name ties the drawing frame to the slicer parts |

`Picture.update`, `Shape.update` and `Slicer.update` also take their own keys, and apply the common keys first. A picture's own keys are:

| Key | Effect |
| --- | --- |
| `rotationDeg` | Stored as given to 1/60000 degree; `0` removes it |
| `flipH`, `flipV` | `false` removes the flip |

A rotation that is not finite or lies beyond about ±35791 degrees throws `StatusCode.InvalidArgument`, and a rotation change alone never moves the anchor. Python spells the keys `rotation_deg`, `flip_h` and `flip_v`.

Python's `update(name=, description=, hidden=, anchor=)` takes the anchor as a `DrawingAnchorInput`, as in `picture.update(anchor=DrawingAnchorInput(from_row=2, from_col=0))`.

### Z-order and snapshots

`setZOrder(index)` and `snapshot()` are members of `Picture`, `Chart` and `Shape`. A `Slicer` has `setZOrder`; a slicer has no `snapshot`.

`setZOrder(index)` moves the object to an index of `ws.listDrawings()`, where `0` is the back and the last index is the top.

`snapshot()` captures an opaque, versioned byte string containing the object's list position, element, relationships, and media or chart parts. `ws.restoreDrawing(bytes)` replaces the object with the same id at its recorded position and returns its handle. It accepts `{ assignNewId: true }` (Python `assign_new_id=True`) to add a copy on top with a fresh id. A snapshot can be restored into another sheet.

Parsed drawings are required, which includes drawings loaded from XLSB. A retained XLSB drawing the reader cannot lift reports `StatusCode.IoDrawingUnparseable`.

### Drawing bindings

The C calls are `fm_get_image_info`, `fm_sheet_get_drawing_object_count`, `fm_sheet_get_drawing_object_at`, `fm_sheet_get_picture`, `fm_sheet_add_picture`, `fm_sheet_remove_drawing`, `fm_sheet_update_drawing`, `fm_sheet_set_drawing_z_order`, `fm_sheet_snapshot_drawing`, and `fm_sheet_restore_drawing`; they take the sheet index and object id that a handle carries. The renderer and hit testing remain outside this API.

### Example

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

### Saving to XLSB

Pictures, charts, and shapes are written to XLSB as a sheet drawing. A drawing that also holds slicer frames, SmartArt, or other non-chart graphic frames is not linked.

Notes, their drawing, threaded comments and persons are written for each sheet and read back on load, and a note's formatted runs keep their fonts. A note without a revision id gets the one Excel assigns, built from the sheet's tab position and the note's place among that sheet's notes. A note created through the API has no revision id; editing a loaded note keeps its id.

`deferredFeatureCount` on the `wb.saveWithDiagnostics(WorkbookFormat.Xlsb)` result (Python `save_with_diagnostics(format=...)`, `deferred_feature_count`) reports these omissions. An unlinked drawing counts once per sheet, not once per picture.

A drawing loaded from XLSB is listed and editable like an XLSX drawing; one the reader cannot lift is retained verbatim and passes through on save. See [File formats](/workbook/file-formats) for the full boundary. Legacy note text and regenerated comment VML geometry approximate Excel.

### Pictures in cells {#pictures-in-cells}

A picture placed in a cell, as Excel's Place in Cell does, is a value of its own kind: `ValueKind.Picture` (Python `ValueKind.PICTURE`, C `FM_VALUE_KIND_PICTURE`). Code that switches over every `ValueKind` needs a case for `Picture`.

#### Reading cell pictures

| Call | Returns |
| --- | --- |
| A tagged read | A `PictureValue` whose `pictureId` names the picture (Python `Value.picture_id`, C `fm_value_t.u.picture_id`) |
| `ws.getValue`, `toNative` | An `ExcelPicture` (Python `to_native`), which prints as `[picture]` |
| `wb.getCellPicture(pictureId)` | The `CellPicture` of an id, or `null` when the workbook has no such picture (Python `Workbook.get_cell_picture`, C `fm_workbook_get_cell_picture`) |
| `ws.getCellPicture(row, col)` (or an A1 address) | The picture of a cell directly, including one a formula produced or a spill member holds |

A `CellPicture` is the `ImageProperties` of the image (`format`, `widthPx`, `heightPx` and `bytes`) plus `altText`, which is `null` when there is none. The id belongs to one workbook and still names its picture after the last cell holding it is cleared.

#### Placing a picture

`ws.setCellPicture(row, col, { bytes, altText? })` places an image. `ws.setValue(cell, picture)` with an `ExcelPicture` or a `PictureValue` places the picture an id names, which copies a picture to another cell. Either write replaces a formula in the cell.

`ws.setCellPicture(row, col, null)` removes a placed picture and empties the cell; it does nothing to a formula cell or a spill member whose result is a picture.

A picture in the way of a spill, or in a cell of an array formula's range other than its anchor, blocks the formula and its anchor reads `#SPILL!`.

PNG and JPEG are stored as given, and bytes identical to a picture already in the workbook share its image. Trailing spaces of `altText` are removed, and an omitted, `null` or empty `altText` means none.

A write fails in these cases:

| Condition | Result |
| --- | --- |
| An id the workbook has no picture for | `StatusCode.NotFound` |
| Another format or empty bytes | `StatusCode.IoImageUnsupported` |
| A picture over 32 MiB | `StatusCode.SecurityResourceLimit` |
| `setCellPicture` on a workbook that keeps its rich values as stored ([File formats](/workbook/file-formats)) | `StatusCode.IoFeatureNotWritable`, since that layout cannot take a new picture |

A refused call leaves the cell as it was.

Python spells the calls `get_cell_picture()` and `set_cell_picture()`, takes a `CellPictureInput(bytes, alt_text=None)`, a `CellPicture` read back, or `None`, and names the fields `bytes`, `alt_text`, `format`, `width_px` and `height_px`.

#### Formulas and saving

A formula that reads a picture cell returns the picture, so `=A1` over a picture cell has this kind, as does an evaluation result that contains one. `TYPE` gives 128, `ISERROR` gives `FALSE` and `COUNTA` counts the cell. A function that needs a number or text from it, as `A1&"x"` does, gives `#VALUE!`.

`.xlsx` and `.xlsb` keep placed pictures and formula-result pictures, with their alt text; a picture whose media part is missing is saved as a plain `#VALUE!` cell. The remaining differences from Excel are listed under [Remaining differences](/compatibility/edge-cases/differences).
