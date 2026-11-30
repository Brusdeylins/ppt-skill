# Changelog

## 1.3.0

- **Group children by path.** `el.set` and `el.rm` address a child of a
  group by its path of names, `"name": ["Gruppe", "Kind"]` (nested
  groups one name per level; a plain name stays a top-level element).
  `state --level full` lists a group's `children`, each with its `path`
  and its `frame` on the slide (the groups' scaling and offsets applied;
  a mirrored group reads `flipH`/`flipV`); `--level text` lists their
  texts with the path. An `el.set` frame of a child is given on the slide
  and converted into its group's coordinates, the group fitted to its
  children again as PowerPoint does (not inside a rotated or mirrored
  group: `E_SCHEMA`); an `el.rm` of a child removes it from its group
  (not the last one: remove the group). An unknown path fails with
  `E_ADDR_NOTFOUND` at plan time. `text.replace` leaves out a child an
  earlier op of the document changed, as it does for top-level elements.
- **Glued connectors.** An `el.add` connector end is a point `[x, y]` or
  glued to an element, `{"el": "Box", "side": "right"}` (`side` `top`,
  `right`, `bottom`, `left`, or `auto` -- the default: the side facing
  the other end; `el` a name or a group child's path), and `route` gives
  its path: `straight` (default), `elbow`, `curved`. A glued or
  elbow/curved connector is written as PowerPoint writes one: a
  `p:cxnSp` with `a:stCxn`/`a:endCxn` (the shape id and the connection
  site of the side) and the preset geometry of its path
  (`straightConnector1`, `bentConnector3`/`curvedConnector3` with the
  middle segment's adjustment, `bentConnector2`/`curvedConnector2` for
  sides on different axes, turned by 90 degrees for a vertical start,
  flipped as needed). pptc glues to rectangles and their kin, ellipses,
  diamonds, triangles, the common flowchart shapes, textboxes, pictures
  and placeholders; a group, table, chart or line fails with `E_SCHEMA`.
  An `el.set` frame of an element routes every connector glued to it
  anew -- in the same apply and in later ones, connectors glued in
  PowerPoint as well, and those glued to the children of a moved group
  -- and the apply names them in `result.rerouted` (also on `--dry-run`);
  one glued to a geometry pptc knows no connection sites of keeps its
  place (`W_CONNECTOR_UNROUTED`). A glued connector takes no `el.set`
  frame (it follows its ends). An `el.rm` of an element unglues the
  connectors glued to it: they keep their place, unglued at that end
  (`W_CONNECTOR_UNGLUED`); removing an element a connector of the same
  document is glued to fails. `state` reads a connector's `from`/`to`
  (`{el, side}`) and `route` back.
- **Connector guard.** The content guard compares every connector of a
  touched slide: its geometry and glue change only where the plan routes
  it anew or gives it a frame; it may only lose the glue to a shape that
  left the slide -- anything else fails with `E_INTEGRITY`.
- **Border dash on shapes.** Textboxes and shapes take `dash` (the
  connector's vocabulary, now complete: `solid`, `dash`, `dot`,
  `dashDot`, `longDash`, `longDashDot`, `longDashDotDot`, `sysDash`,
  `sysDot`, `sysDashDot`, `sysDashDotDot`) with their `border`; `el.set`
  takes `dash` on placeholders, textboxes, shapes, pictures and
  connectors; `state` reads a dash that is not solid back.
- **el.set rename.** `el.set` `rename` gives an element a new name
  (`cNvPr@name`); later ops of the document address it by the new name,
  an element of the same document gets exactly that name. A name another
  element beside it (on the slide, or in its group) is addressed by fails
  with `E_ADDR_AMBIGUOUS`. pptc never renames an element on its own.
- **CI on three platforms.** A GitHub Actions workflow runs lint, the
  test suite and a smoke apply of the built bundle on Linux, Windows and
  macOS.
- **One step list per slide (internal).** The work on a slide is no
  longer applied kind by kind (layout change, text.replace, removals,
  fills, edits, background, footer band, notes, elements, stacking
  order) with the planner patching the op order back in (superseded
  texts, dropped edits, redirects of edits to a footer-band copy in the
  engine); the planner files every op as a step of ONE list per slide
  (`SlidePlanEntry.steps`: `relayout`, `replace`, `remove`, `fill`,
  `edit`, `background`, `band`, `notes`, `add`, `zOrder`) and both its
  own model of the slide and the engine replay that list in order -- the
  engine through a table of one handler per step kind, so later step
  kinds (animations) add a handler, not a phase. Where the ops' contract
  needs it the planner files a step ahead: layout changes and
  text.replace first (they read the slide as it came), a fill ahead of
  the edits of its placeholder, a footer-band step and a removal ahead
  of the stacking moves. The footer band is modelled in the planner:
  the layouts' footer, slide-number and date placeholders are read per
  layout, and the steps addressing a band placeholder set anew carry
  its type, so el.set, el.rm and stacking moves compose with a
  slide.fill `footer`/`slideNumber`/`date` in op order. The results are
  unchanged for every document but the three cases below -- all golden
  snapshots, the private goldens and a differential run of about 5,000
  random op documents against the 1.2.0 engine agree.
- **el.rm after a slide.fill footer.** An `el.rm` of a footer,
  slide-number or date placeholder after a `slide.fill` set it anew in
  the same document removes the layout's copy; it was cloned back.
- **A slide number turned on keeps an el.set text.** `slideNumber: true`
  or `date: true` on a layout without that placeholder keeps the slide's
  own as it is -- an earlier `el.set` text of it in the same document is
  no longer dropped.
- **Footer-band copies in the stacking order.** The layout's copies a
  `slide.fill` footer, slide number or date brings in (in front) now lie
  over the slide's other shapes in the planner's stacking order too: a
  panel that gets text under one warns (`W_ELEMENT_OVERLAP`) as for any
  other element in front of it.
- **Shared XML helpers (internal).** The six copies of the direct-children
  query (text writer, in-place edits, chart reader, workbook, repairs,
  reader) are one helper in `engine/xml.ts` (`childrenOf`, `childOf`,
  `childrenNS`); the plain-panel predicate of the overlap lint is one
  function (`plainPanel`); el.set's table and chart planning have modules
  of their own (`core/ops/el-set-table.ts`, `el-set-chart.ts`).

## 1.2.0

- **PptxGenJS 4.0.1.** The `el.add` generator moves from 3.12.0 to 4.0.1,
  again pinned exactly. Its `exports` map makes the bundler and the tests
  load the ESM build, whose default export is the generator class itself;
  a unit test asserts it. The generated slide, chart and workbook XML stays
  identical for every element type; only the PNG fallback of an SVG image
  changed: it now holds the SVG bytes instead of PptxGenJS' "broken image"
  placeholder, as 4.0.1 no longer replaces it in Node. The bundle shrinks
  from 1.93 MB to 1.89 MB.
- **Picture placeholders crop.** An image filled into a picture
  placeholder used to be stretched to the frame; it is now cropped to it,
  centered, as PowerPoint does (`a:srcRect` from the image's pixel size).
  The new fill field `fit` chooses `crop` (default), `contain` (the frame
  stays and the whole image fits inside it, centered -- the rest of the
  frame stays empty; written as negative `a:srcRect` insets, exactly what
  PowerPoint's Crop > Fit writes, so a full-bleed placeholder keeps the
  template's geometry) or `stretch` (as before). Pixel sizes
  come from a small own header reader for PNG, JPEG (EXIF rotation
  honored), GIF, WebP, BMP and SVG; an unknown size stretches.
- **Text carries its language.** Every run pptc writes -- placeholder
  fills, `el.set`, footers, notes and `el.add` textboxes, shapes and table
  cells -- carries `lang`: the custom property `pptcDeckLang` (a tag like
  `de-DE`, a bare code or a language name), else the deck's default text
  language, else the first run language on a slide, `en-US` only as the
  last resort. PptxGenJS wrote `en-US` everywhere, so German decks were
  spell-checked as English. `textbox`, `shape` and `table` elements,
  paragraphs and runs take their own `lang`.
- **Connector arrows.** `connector` elements take `startArrow`/`endArrow`
  (`none`, `arrow`, `triangle`, `stealth`, `diamond`, `oval`) at their
  `from`/`to` end, also for lines drawn right to left; `dash` gains
  `dashDot` and `longDash`.
- **Table columns and cells.** `table` elements take `colWidths` (inches,
  as `state` reports them -- scaled to `frame.w` when that is given) and
  `colAlign` (`left`/`center`/`right` per column). A cell is a plain value
  or a styled cell `{text, bold, fill, color, align, valign, colspan,
  rowspan, textDirection}` with rich text; cells covered by a span are
  left out of their rows, as in HTML. A grid that does not add up and
  per-column lists of the wrong length fail with `E_SCHEMA`.
- **Text direction.** `textDirection: horizontal|rotate90|rotate270|stacked`
  on textboxes, shapes, tables and table cells (`vert`, `vert270`,
  `wordArtVert`). The capacity of a layout placeholder whose text runs
  vertically swaps width and height, and the overlap lint takes the
  axis-aligned box a rotated element covers.
- **Theme colors.** Every color field -- `el.add` fills, borders, fonts,
  lines, table and chart colors, rich-text runs, slide backgrounds,
  `el.set` -- accepts a theme slot (`accent1`-`accent6`, `tx1`, `tx2`,
  `bg1`, `bg2`, `dk1`, `lt1`, `dk2`, `lt2`, `hlink`, `folHlink`) besides hex and writes it as
  `a:schemeClr`, so the element follows the template's color scheme.
  PptxGenJS knows only some slots and writes chart series colors as RGB,
  so theme colors pass it as unused hex tokens (one per slot, all distinct
  from the token of text without a color) that are turned into
  `a:schemeClr` on its output. `state` keeps resolving colors to RRGGBB.
  The skill steers text to `tx1`/`tx2` and fills to `bg1`/`bg2` (they
  follow the master's color map), `dk1`/`lt1`/`dk2`/`lt2` only for
  contrast on images.
- **Fill transparency.** A solid fill takes `transparency` in percent (0
  opaque - 100 invisible), written as its color's `a:alpha`: on `el.add`
  textboxes, shapes and table cells next to `fill` (without one:
  `E_SCHEMA`), and on `el.set` with a new fill or on the element's own
  solid fill (one without needs `fill`: `E_SCHEMA` at plan time); a new
  `fill` keeps the element's transparency. `state --level full` reports
  it.
- **Image fit.** `el.add` images take `fit: crop|contain|stretch`
  (default `stretch`, as before) with the same centered crop and contain
  as picture placeholders: the given frame never changes.
- **Guide lint.** On a deck whose slide master carries drawing guides
  (`p15:sldGuideLst`), the new warning `W_OFF_GUIDE` flags an `el.add`
  element or an `el.set` frame change whose edge leaves the guide-aligned
  `contentArea` or lies near but not on a guide or content-area edge
  (0.02" to 0.25" away) -- agents placed elements inside the content area
  but a little off its guides (0.9" instead of 0.68"). The message names
  the element, the edge and the position to snap it to (`edges[].snapTo`);
  `--strict` escalates it. Elements at the back, lines, connectors,
  prompt boxes and elements at a slide edge (full-bleed) are exempt, a
  textbox counts by its box edge, decks without guides never warn. The
  skill places edges on the guides and documents `margin: [0, t, 0, b]`
  for text that must start flush with a guide.
- **Chart labels and axes.** Charts take `labels` (`value`, `percent`,
  `format`, `position`), `axes.x`/`axes.y` (`title`, `min`, `max`,
  `format`), `legend` as a position (`top`/`bottom`/`left`/`right`),
  `stacked: "percent"`, `smooth` and a doughnut `holeSize`; options a chart
  type does not support (a label position PowerPoint rejects, axes on a
  pie, ...) fail with `E_SCHEMA`. Scatter and bubble charts were written
  without any series; their series now share one x column (required to be
  the same for every series).
- **Shape presets.** `shape` elements take 28 more preset geometries --
  `round1Rect`, `round2SameRect`, `snip1Rect`, `parallelogram`,
  `trapezoid`, `octagon`, `plus`, `donut`, `pie`, `blockArc`, `can`,
  `frame`, `leftRightArrow`, `upDownArrow`, `notchedRightArrow`,
  `curvedRightArrow`, `circularArrow`, `homePlate`, the callouts
  `wedgeRectCallout`, `wedgeRoundRectCallout`, `wedgeEllipseCallout`, the
  brackets and braces `leftBracket`, `rightBracket`, `leftBrace`,
  `rightBrace`, and `flowChartDocument`, `flowChartPredefinedProcess`,
  `flowChartConnector` -- each written as its `a:prstGeom` and read back
  by `state` as `shape`.
- **Stacking order.** Every `el.add` element takes `zOrder`: `front` (the
  default, as before), `back` (behind every shape), `forward`/`backward`
  (placed in front, then one shape up/down); `el.set` `zOrder` moves an
  existing or planned element of any type. The moves follow the op order
  and come after the document's new elements are in place; `state --level
  full` lists the shapes back to front. An element sent to the back
  covers nothing, so the overlap lint leaves it out -- also as an
  obstacle of the elements after it in the document (text on a
  background panel). The lint's obstacles are text placeholders and the
  footer band, textboxes and shapes with text, tables, charts and groups;
  pictures, lines, prompt boxes and textboxes or shapes without text (a
  panel) never count -- in the apply that adds them and in later ones, so
  text added onto an earlier apply's panel passes `--strict`; a panel
  that `el.set` gives text (not at the back) warns for every element
  lying over it, existing or added in the document. A
  `forward`/`backward` step of a new element counts only the shapes there
  at its op, not those later ops add.
- **Text layout.** Textboxes and shapes take `valign` and `margin`;
  paragraphs `spaceBefore`/`spaceAfter` (pt), `lineSpacing` (multiple) and
  `bullet: "number"`; runs `strike`, `superscript`, `subscript` and
  `highlight` -- in `el.add` as well as in `slide.fill` and `el.set`. Shape
  text takes rich text. A run's `font` also takes the theme fonts `+mj-lt`
  (heading) and `+mn-lt` (body), so text follows the template's fonts
  (`el.add` writes the theme's East Asian and complex-script fonts
  `+mj-ea`/`+mj-cs`, `+mn-ea`/`+mn-cs` beside them). A paragraph of several runs in an `el.add` textbox
  got one paragraph property set per run from PptxGenJS (invalid after the
  first run, and a bulleted run started a new paragraph); it now keeps one.
  There is deliberately no shrink-to-fit: overflowing text stays a
  `W_TEXT_OVERFLOW` to shorten or split.
- **`el.set` changes elements in place.** Besides `text`, `el.set` takes
  `frame` (`x`, `y`, `w`, `h`, `rotation` -- the given keys move, resize
  or rotate; a placeholder that inherits its frame gets the layout's frame
  written into the slide, a group keeps its children's coordinates, a
  table's columns and rows scale, a horizontal or vertical line or
  connector keeps its own flat frame -- `w` or `h` 0 only there), `fill`, `transparency`, `border`, `borderPt`,
  `fontColor`, `altText`, `title`, `hyperlink`, `image`, `zOrder` and, for tables,
  `cells` (`[{row, col, text}]`, 0-based grid position, header row 0),
  `addRows` (`{at, rows}`, in the format of the neighbouring body row;
  never above a header row) and
  `removeRows` (indices) -- each checked against the element's type at
  plan time (`E_SCHEMA` otherwise; text for a table, chart, picture,
  connector or group used to vanish silently or replace the text of a
  group's first child). A table keeps its style and cell formatting and
  its frame's height follows the rows; covered cells of a merge, rows of a
  vertical merge and positions inside one fail, also after earlier row
  changes in the same document. `el.set` also changes elements planned
  earlier in the same document and the placeholders of slides added in
  it; the overlap lint sees the planned frames and lints a moved element.
  New text that sets no format keeps the first paragraph's and run's
  format (alignment, bullets, font, size, color, language) instead of
  falling back to the layout's. Ops of one document that meet on an
  element compose in op order although the engine applies a slide's work
  by kind: `el.rm` drops the element's earlier edits and stacking moves,
  a later `slide.fill` text replaces an earlier `el.set` text (an
  `append` to it fails with `E_SCHEMA`) and `title:` selectors follow,
  and an `el.set` on a footer, slide-number or date placeholder -- its
  stacking move included -- holds although a `slide.fill` sets that field
  anew in the document (on the layout's copy, or on the slide's own one a
  layout without that placeholder keeps; `false` removes it, a later
  `el.set` on it fails with `E_ADDR_NOTFOUND`).
- **Chart data in place.** `el.set` takes `data` on a chart -- one made
  by pptc or in PowerPoint/Excel, a template's included -- in the `el.add`
  vocabulary: `{categories, series: [{name, values}]}`, scatter/bubble
  series `x`/`y`/`size`; without `categories` a category chart keeps its
  own (multi-level categories can only be kept). The chart part's caches
  (series names, categories, values, point counts) are rewritten series
  by series, a number cache keeps its format code; a series beyond the old
  ones is cloned from the last one (format, labels; a fresh index, order
  and unique id; the next colour: the next theme accent, pptc's next
  default colour, else PowerPoint's automatic one), trailing series go,
  and per-point formats, labels and legend entries of points or series
  that are gone go with them. Type, axes, labels, colours, legend and
  extensions stay. The formulas point at the new ranges on the chart's own
  sheet (series in columns or in rows), and the embedded workbook follows:
  header row, category column, value columns, shared strings, the sheet's
  dimension and the table over the data (a calculation chain naming an
  overwritten formula cell goes), so PowerPoint's *Edit Data* shows the
  new data. A workbook linked from another file, unreadable, or not
  holding the data as one table stays as it is with the new warning
  `W_CHART_WORKBOOK`. Data of the wrong shape (values per series against
  the categories, x/y against values, a bubble without sizes, a
  combination with scatter/bubble) fails with `E_SCHEMA` at plan time; a
  chart planned earlier in the document gets its data replaced and checked
  as an `el.add` chart. The content guard lets exactly the chart part and
  its workbook change (by the slide's relationship id, a copy's too);
  the chart's style, colours and images, the slide's other charts and
  every untouched slide stay checked. `state --level full` reads a
  chart's data back (`chart`: type, categories, series with names and
  values, `multiLevel`), and the rev covers it. The skill updates the
  numbers of an existing chart instead of rebuilding it, reads its data
  first and asks for missing values instead of inventing them.
- **Table styles.** `el.add` tables and `el.set` on a table take
  `style`: one of PowerPoint's 74 built-in table styles by name
  (`"Medium Style 2 - Accent 1"`, `"Light Style 1"`, `"Themed Style 1 -
  Accent 2"`, `"No Style, Table Grid"` -- also `"Table Grid"`; case and
  spacing do not count) or GUID, or a style the deck defines in its
  `ppt/tableStyles.xml` by name or GUID, written as `a:tblPr/a:tableStyleId`.
  The built-in names and GUIDs are fixed and ship with pptc, verified
  against Microsoft's list and LibreOffice's predefined styles (both agree
  on all 74); PowerPoint and LibreOffice draw a built-in style from its
  GUID alone, so no definition is copied into `tableStyles.xml`
  (PowerPoint writes it when it saves). An unknown name or GUID fails
  with `E_SCHEMA` at plan time, naming the deck's own styles. A styled
  `el.add` table gets none of pptc's own table format -- no bold white
  header on dark gray, no cell borders (PptxGenJS writes empty ones that
  would hide the style's) --, only the fills, colours and borders the
  payload gives (`headerBg`, `headerFg`, `altRowBg`, `border`, cell
  `fill`/`color`), so the template's style shows. `el.set` `style` takes
  the cells' own fills (a picture fill stays), borders, text colours and
  bold away for the same reason; `cells` in the same op apply after it.
- **Table style options.** `banding: {firstRow, lastRow, firstCol,
  lastCol, bandRow, bandCol}` on `el.add` and `el.set` -- PowerPoint's
  *Table Style Options* (`a:tblPr` attributes): header row, total row,
  first and last column, banded rows and columns, as the style draws
  them. `el.add` keeps the header row of `headers` and bands the rows of
  a styled table unless `banding` says otherwise; `el.set` changes the
  given flags only (`firstRow` decides whether `addRows` may insert at 0).
- **Table columns in place.** `el.set` takes `addCols: {at?, cols |
  count}` -- one array per new column with one value per row, header row
  first, or `count` empty columns -- and `removeCols: [indices]`, in the
  order rows removed, columns removed, rows added, columns added, style
  and options, cells. A new column takes the format of its left
  neighbour (the first column at 0; a merged neighbour's top-left cell)
  and its width; the frame's width follows the column widths. A column
  of a horizontal merge cannot be removed, a column not inserted inside
  one, and counts that do not fit fail -- all at plan time; a column a
  vertical merge alone covers goes with it. On a table planned in the
  same document `colWidths`, `colAlign` and the frame width follow.
- **Table cell formats in place.** `el.set` `cells` take `fill` (with
  `transparency`), `color`, `bold` and `align` besides `text` (now
  optional): a fill replaces the cell's, its text then takes `dk1` or
  `lt1` by contrast with it (as on `el.add` cells) unless `color` is
  given; theme slots are written as `a:schemeClr`.
- **`state` reads table styles back.** `--level full` reports a table's
  `style` (the name of a built-in or deck style, else the GUID), its
  `banding` flags that are on and the `cellFills` (row, col, RRGGBB,
  `transparency`), and the deck's `tableStyles` (`default`: the style
  PowerPoint gives new tables, `defined`: the deck's own styles).
- **Alt text.** Every `el.add` element takes `altText` and `title`, and
  `el.set` sets or (with `""`) removes them on any element
  (`cNvPr@descr`/`@title`). PptxGenJS described every `el.add` picture by
  its local file path, which leaked into the deck; the description is now
  the given alt text or none.
- **Image replace.** `el.set` `image` puts another image into a picture
  or a filled picture placeholder: a new media part, the frame and the
  animations stay, the image is cropped centered to fit the frame (an
  image of unknown size stretches), an SVG shows through PowerPoint's SVG
  extension; a contained picture (a negative crop inset) gets the new
  image contained. The content guard learned the
  swap: the new image (by content hash) must come, the old one may go --
  counted as a multiset, so an image moved from one picture to another
  or two exchanged images pass in either op order and are still checked;
  any other change of the slide's images still fails the apply.
- **Text replace.** The new op `text.replace {find, replace, slide,
  matchCase, wholeWord, notes}` replaces plain text -- a case-insensitive
  substring match by default, within one paragraph (a line break in
  `find` or `replace` fails with `E_SCHEMA`) -- in the shapes,
  placeholders and table cells of the deck or one slide, in the notes on
  request, never in fields. A match may span runs split by formatting: the
  first touched run takes the replacement and keeps its format. The op
  sees the deck after every earlier op of the document -- planned texts,
  elements, footers and notes are replaced while planning, the existing
  content by the engine without what an earlier op replaced or removed --
  and title selectors after it see the new titles. The apply result
  reports `replacements` per op (count and slides; not under `--dry-run`,
  which previews no counts); zero matches is no error. The content guard
  lets the notes of a slide change only where a replacement counted in
  them.
- **Slide number and date.** The fill fields `slideNumber` and `date`
  clone the layout's slide-number and date placeholders with their field
  (`true` -- on a layout without one the slide keeps its own, if any;
  likewise a `footer` text goes into the slide's own footer there) or
  remove them (`false`); `pptc footer` takes `--number` and
  `--date`. Footer, slide-number and date clones now go in front of the
  shape tree's extension list (a footer used to be appended after it) and
  get relationships of their own for what the layout content references
  (a footer's link pointed at whatever relationship of the slide had the
  layout's id).
- **Sections.** The fill field `section` on `slide.add`/`slide.fill`
  starts a PowerPoint section at the slide (created if missing): it runs up
  to the next section start, so a slide inside a section splits it, and a
  section left without slides goes. In a deck without sections the slides
  before it form "Default Section", as in PowerPoint. The new ops
  `section.rename {from, to}` and `section.rm {name}` rename a section and
  remove one -- its slides join the previous section, the next one when it
  was the first. Names are unique (`E_SCHEMA` for a name in use,
  `E_ADDR_NOTFOUND` for an unknown one). The plan models the sections once
  an op touches them, so section ops compose with the adds, copies and
  moves of the same document (which join their predecessor's section, as
  before); kept sections keep their id, and the `rev` covers the sections.
- **Slide links.** `hyperlink` takes a URL or a slide link `slide:SEL`
  (`slide:$ref`, `slide:id:256`, `slide:title:Agenda`, `slide:index:2`) on
  runs, and on textboxes, shapes and pictures as the click target of the
  whole element (`el.add`; `el.set` also on placeholders, `""` removes it)
  -- an agenda that jumps to its chapters, a back button. A slide link is a
  slide relationship with `ppaction://hlinksldjump`; its target is resolved
  after the whole document, so slides added later in it count and moved
  slides stay the target, and a target that does not exist then fails
  with `E_ADDR_NOTFOUND`. Links to slides a later apply removes are
  dropped as before; copies keep their links. PptxGenJS never writes a
  slide link (its own would point at a generator slide).
- **Layout change.** `slide.fill` takes `layout` (index or exact name):
  the slide takes another layout, as PowerPoint's Home > Layout does. Its
  placeholders are matched to the new layout's by type and idx (title to
  title, the footer band by type, text between body, subtitle and content
  placeholders, a picture, table or chart into its own kind or a content
  placeholder): a matched one keeps its content and takes the new frame
  unless it has one of its own (a picture is cropped anew the way it was
  fitted), an unmatched one with content stays where it was (frame
  written from the old layout, a fresh idx when the new layout uses its
  own; `W_ELEMENT_OVERLAP` when it covers a new placeholder), an empty one
  goes; free elements stay. The op's fills and every later op address the
  new layout -- its placeholders the slide lacks come empty, as in
  PowerPoint (the footer band keeps its rules), pptc's own `PptcPh-<idx>`
  names follow the idx, text that no longer fits warns. The content guard
  keeps checking the slide (a removed empty placeholder may take only the
  layout content it showed, a new one bring only the layout's),
  the other slides keep their bytes. A slide added in the same document
  takes its layout from `slide.add` (`E_SCHEMA`).
- **`state` reads back what can be written.** `--level full` reports
  `altText`, `title`, `rotation`, `lang`, `valign`, `margin`,
  `textDirection`, connector arrows, fill `transparency`, table `merges`,
  `cellTextDirections` (covered cells read as `""`) and `headerRow`, the click target of
  runs and elements (`hyperlink`: the URL or `slide:id:N`) and the new
  run and paragraph formats in `paragraphs`; `--level text` and `full`
  report each slide's `section` and the deck's `sections` in order.
- **Skill.** The `ppt` skill documents every 1.1 and 1.2 op and field
  (`el.set` in place, `text.replace` and its `replacements`, sections,
  slide links, the layout change (only on the user's request), `fit`,
  `lang`, theme colors and fonts, fill transparency, the stacking order,
  the shape presets, slide number and date, the `el.add` options, alt
  text -- also with a replaced image --, table styles, style options,
  columns and cell formats: the template's table style before
  hand-colouring), how to report `W_REPAIRED` and
  `W_INPUT_DEFECT`, the `E_INTEGRITY` recovery, and its content rules: no
  shrink-to-fit, images replaced only on the user's explicit request, alt
  text on images and charts, a section per chapter and an agenda that
  links to its chapters.
- **Fix: control characters made decks PowerPoint could not open.** A
  vertical tab -- the line break inside a paragraph, as PowerPoint and
  python-pptx export it -- and other control characters went unfiltered
  into slides, notes and the app properties, and `verify` passed the
  broken parts. A `\v` in text is now a line break (`a:br`) in every text
  writer (fills, `el.set`, notes, footer, `el.add` through PptxGenJS'
  soft breaks), and `state` reads a line break back as `\v`, so texts and
  `title:` selectors round-trip. Every other character XML 1.0 cannot
  store (and `\v` outside text: names, alt texts, properties, chart
  labels, `text.replace`) fails with `E_SCHEMA` naming the field; slide
  titles copied into the app properties leave them out. `verify` checks
  every part for such characters, raw or as a reference; an input deck
  that already carries one keeps it (`W_INPUT_DEFECT`).
- **Fix: speaker notes lost the slide image and slide number.** Writing
  notes built a fresh notes part with a lone body placeholder of idx 1,
  which inherited the frame of the notes master's date placeholder. An
  existing notes part now keeps everything but the text of its notes
  body; a new one is built from the notes master's placeholders (slide
  image, notes body with the master's idx, slide number with its field),
  as PowerPoint does.
- **Fix: `meta.props` emptied custom properties of other types.** Every
  custom property was rewritten as a string: numbers, dates and booleans
  lost their value, a linked property its link. Only the properties the op
  names change now (to a string value); every other one stays as it is.
- **Fix: `el.add` text was black.** PptxGenJS colors text without a
  color black, so textboxes, shapes and table cells ignored the template's
  text color. Such text now has no color of its own and takes the
  template's; table headers keep their white on the default dark fill.
  On a fill -- of a textbox, shape, table cell, a `headerBg` without
  `headerFg`, an `altRowBg` row -- it takes the theme's `dk1` or `lt1`,
  whichever contrasts more with the fill (a theme fill resolved through
  the first master's theme and color map; a transparent fill judged as it
  shows, blended over `bg1`), so a light fill on a dark template is no
  white on white. An `el.set` `fill` keeps the text color -- the skill
  gives `fontColor` with it.
- **Fix: `el.set` text with formatting dropped the kept format.** A
  paragraph or run that set any field of its own was written from scratch;
  the given fields are now merged onto the kept first paragraph's and
  run's format (a bold run in a 24 pt Georgia box stays 24 pt Georgia).
- **Fix: `bullet: true` outside placeholders.** Textboxes, shapes and table
  cells got no bullet from the text writer (`slide.fill`, `el.set`), and
  `el.set` removed the bullets of a bulleted textbox. Where no list style
  brings one, `bullet: true` now writes a bullet character with a hanging
  indent (as PptxGenJS does), and a kept bullet stays. In a placeholder
  the inherited list style decides by level -- the slide's own, the
  layout placeholder's, the master placeholder's, the master text style
  --, so a subtitle, caption or section-header placeholder whose level has
  `buNone` gets a bullet character too. `el.set` text with another `level`
  than the kept paragraph drops the kept indent (a kept bullet takes the
  new level's hanging indent), so the level takes effect. A bullet or
  number over a kept paragraph without a hanging indent (PowerPoint's
  `marL="0" indent="0"` of switched-off bullets) gets one: a placeholder
  drops the kept indent for its list style's, elsewhere the bullet's own
  is written -- for `"number"` too.
- **Fix: replaced text kept the old shrink scale.** PowerPoint's computed
  `fontScale`/`lnSpcReduction` of the old text stayed with the new one;
  replaced text drops both (`normAutofit` stays).
- **Fix: `text.replace` skipped charts and SmartArt silently.** It still
  leaves their text as it is, but now reports a targeted slide whose chart
  text (titles, series names, categories -- not the cached numbers) or
  SmartArt holds a match (`W_REPLACE_SKIPPED`, naming the part).
- **Fix: percent-stacked area charts were drawn as standard areas.**
  PptxGenJS 4.0.1 writes an area chart's grouping only for `stacked`;
  `area` and `areaStacked` with `stacked: "percent"` now get
  `c:grouping percentStacked`.
- **Fix: a slide-number or date placeholder with a picture failed.** When
  the layout's placeholder content holds an image, showing it again
  (`true` on a slide that has it) or removing it (`false`) failed with a
  false `E_INTEGRITY`; the content guard now lets the removed
  placeholder's images go -- and only those.
- **Fix: `addRows` at 0 went above the header row of an existing table.**
  It cloned the header row, where a planned table rejects the position.
  Tables `el.add` creates with `headers` now carry PowerPoint's header-row
  flag (`firstRow`), and `addRows` at 0 on a table with a header row fails
  with `E_SCHEMA` in both cases; removing row 0 removes the flag.
- **Fix: `addRows`/`removeRows` broke the row banding of pptc's tables.**
  A table banded by its own fills (`el.add` `altRowBg`) got an added row
  in the format of its neighbour and kept the fills of the rows around a
  removed one, so two equal rows met. After rows came or went, the body
  rows (without header and total row) of a table whose own fills
  alternate are banded again -- fill and text colour, a cell's own
  highlight stays; a table banded by its style (`bandRow`) needs nothing.
- **Fix: the overflow lint ignored line breaks.** A `\v` line break now
  counts as a line of its own for `W_TEXT_OVERFLOW`.
- **Fix: cloned slide-number and date fields kept the layout's language.**
  They now take the deck language like every text pptc writes.
- **Fix: theme colors resolved against the wrong theme.** `state`
  resolved `schemeClr` fills, borders and text colors against the first
  theme part of the archive, which in many templates belongs to the notes
  or handout master, so it reported other colors than PowerPoint shows.
  One shared resolver (`engine/theme`) now follows slide, layout, master
  and theme, and maps `tx1`/`bg1`/`tx2`/`bg2` through the master's color
  map and the layout's and slide's overrides; `state`, the template info
  (`tpl describe`) and the text color `el.add` picks on a fill (now per
  target slide's master) use it.
- **Fix: removing an animated element made PowerPoint repair the deck.**
  pptc ignored a slide's animations (`p:timing`): `el.rm` of an animated
  shape, or a footer-band placeholder removed or set anew, left effects
  and build entries pointing at the missing shape id. A shape leaving a
  slide now takes exactly its animation effects along -- the effect, a
  media node playing it, an interactive sequence it triggers, its
  `p:bldP`/`p:bldGraphic`/`p:bldDgm`/`p:bldOleChart` entries -- with the
  click groups and sequences that become empty; the timing goes only when
  nothing is left of it, every other node keeps its bytes. `verify` and
  the self-verify report an animation targeting a missing shape (rule
  `anim-target`); an input deck carrying one is repaired the same
  targeted way (`W_REPAIRED`). A dead sound reference inside the timing
  now removes only its media node (else its effect) instead of all
  animations of the slide. Duplicate shape ids keep their animations: the
  first shape of an id keeps it.
- **Fix: a `line` shape without `border` failed.** `el.add` of
  `{type: "shape", shape: "line"}` without a border crashed in PptxGenJS
  (`E_ENGINE`); it now takes the connector's default stroke (`4A4A4A`,
  1.5 pt, `borderPt` sets the width).
- **Fix: text into a placeholder holding a picture, table or chart was
  lost.** After a layout change moved a picture (or a table or chart)
  into a content placeholder, `slide.fill` text into that placeholder
  succeeded and wrote nothing. It now fails at plan time with `E_SCHEMA`
  naming the placeholder and what it holds -- also when the layout change
  is in the same document; `el.set` `text` on such an element already
  failed. The engine backstop: text into a picture or graphic frame fails
  with `E_ENGINE`, a shape without a text body gets one.
- **Fix: `W_OFF_GUIDE` flagged normal gutters and narrow elements.** An
  edge near (but not on) an inner guide -- the half gap of two columns
  around a centre guide -- warned, so `--strict` failed on correct
  layouts. Near misses now count only against the `contentArea` edges;
  inner guides take gutters (columns symmetric around them, equal gaps).
  A narrow element (an edge on a guide, the other one closer than 0.25")
  is no longer told to snap its other edge onto the same guide. An
  element completely inside a band between two adjacent horizontal
  guides above or below the content area (a source line, the AI-image
  note) no longer warns as leaving the content area.
- **Chart data with empty points.** `el.set` `data` takes `null` for a
  value (`values`, `x`, `y`, `size`): an empty point, as `state` reads a
  gap -- the chart caches no point there (the point count stays), the
  workbook cell is emptied. Before, a chart with a gap could not be
  written back without zero-filling it. A chart planned in the same
  document takes numbers only.
- **Fix: a table growing by `el.set` went unchecked.** `addCols`/`addRows`
  (and their removals) resize the table frame; the new frame now gets the
  placement lints of a moved element (`W_ELEMENT_OVERLAP`, `W_OFF_GUIDE`)
  and a new slide-bounds check: a table pushed past the slide's edge
  warns with `W_OFF_SLIDE` (escalated by `--strict`).
- **Fix: chained layout changes missed an overlap.** A placeholder
  orphaned by an earlier layout change of the document and taken by a
  placeholder of the next one keeps its frame; it is now checked against
  the newest layout's placeholders (`W_ELEMENT_OVERLAP`).
- **Fix: placeholders a layout change creates carried a fixed frame.**
  They were cloned with the layout's `a:xfrm`; they now inherit their
  frame, so a later layout change moves them along.
- **Fix: chart workbooks kept leftovers.** After `el.set` `data` the
  embedded workbook dropped no shared strings: the old names and
  categories stayed in `sharedStrings.xml`. Strings no cell uses any more
  go now (the string cells of every sheet renumbered), `count` and
  `uniqueCount` are exact. A series without a name whose name lives in
  the header row is named `Series N` there and in the chart: the
  workbook's table names its columns by the header cells and Excel needs
  them unique and non-empty.
- **Fix: a click group could start with a "with previous" effect.**
  Removing the click effect of a click group (an `el.rm` of its shape)
  left the group's next effect as `withEffect`/`afterEffect` behind a
  click trigger; that effect is now the group's `clickEffect`.
- **Fix: text capacity ignored the layout's own font size.** The capacity
  of a placeholder took the master's title or body size even when the
  layout placeholder sets its own (a 20 pt caption title, a 72 pt
  closing title), so `W_TEXT_OVERFLOW` missed real overflows and `tpl
  describe` reported wrong line counts. It now takes the layout
  placeholder's first-level size (`a:lstStyle/a:lvl1pPr/a:defRPr@sz`),
  else the master's; and a paragraph with an explicit `size` takes lines
  of that size in the overflow lint.

## 1.1.0

- **New engine: decks are edited in place.** Every apply used to rebuild
  the whole deck through `pptx-automizer`, whose count-based, slide-local
  part and id allocation kept moving media, notes, OLE objects, theme
  overrides, SmartArt, tags, links and sections between slides (1.0.11
  fixed the known cases with nine patches of automizer internals). The new
  engine (`engine/inplace/`) changes only what the plan asks for: slides no
  op touches are never re-imported, renamed or re-serialized -- every part
  keeps its bytes. New slides are created from the deck's own layouts,
  copies get their own notes, charts (with workbook), embeddings,
  SmartArt, tags, comments and theme overrides, and every new part name,
  relationship id and slide id continues above everything in use.
  `pptx-automizer` and `engine/automizer-patches.ts` are gone; the bundle
  shrinks from 2.5 MB to 1.8 MB, and a trivial apply on the demo deck
  takes 1.8 s instead of 2.3 s.
- **Untouched slides are checked byte for byte.** Before writing, the
  engine proves that no part of an untouched slide changed; otherwise the
  apply fails with `E_INTEGRITY` and the deck stays as it was. Edited and
  copied slides keep the content check of 1.0.11.
- **Content that would vanish blocks the write.** `W_CONTENT_LOST` is
  gone: content of a slide that would get lost although no op removed it
  now fails with `E_INTEGRITY`, like content that would move.
- **Decks with repair triggers stay editable.** A slide whose input
  carries PowerPoint repair triggers -- duplicate shape ids, dead or
  duplicate relationships (also in its notes, charts or SmartArt),
  references to missing relationships, a notes part belonging to another
  slide (shared, or left over by a removed slide) -- is repaired and
  reported with the new warning `W_REPAIRED`; a link to a missing slide
  goes together with its hyperlink, a placeholder picture fill without
  its picture goes so the layout's fill shows again, any other shape
  without its picture goes alone (not its whole group). Copies of such a
  slide are repaired as well. Triggers in layouts, masters and the
  presentation (a master id of a dead relationship) and slide parts
  outside the slide list are repaired package-wide before anything else.
  All other slides stay untouched.
- **Input defects pptc cannot repair no longer block an apply.** A
  repair trigger the input deck already carried (a slide listed twice,
  ...) stays as it was and is reported with the new warning
  `W_INPUT_DEFECT`; only triggers the apply would add fail with
  `E_INTEGRITY`. Duplicate slide ids get fresh ones, notes without a
  back-reference get one, dead relationships of any package part (e.g. a
  removed thumbnail) are dropped. A dead reference takes down only the
  smallest element that keeps the XML valid -- a picture bullet, a group
  or cell fill, the SVG extension of a picture, a transition sound, the
  animations -- and `W_REPAIRED` names what was removed. A fresh part
  never takes the name a dead relationship points at, so no dead link
  silently comes back to life. Malformed or UTF-16 custom XML, a slide id
  without slide part and app properties without title list no longer
  stop an apply; nor do repairs inside a chart or SmartArt part (a chart
  without its workbook), also on a copied slide. Custom-show titles in
  the app properties stay after the slide titles. Copies keep escaped part
  names escaped once (`my%20image.png`); a replacement character
  (U+FFFD) in slide text is valid; relationships of a missing part are
  dropped; a relationships part named in another letter case than its
  part is found.
- **`verify` checks more.** References to missing relationships in any
  part (1.0.x created such slides from layouts with picture fills), a
  notes part that names another slide, a slide listed twice and slide
  parts outside the slide list are reported. The repeated shape ids of an
  `mc:Fallback` (equations, OLE objects) are no trigger. Part names are
  resolved case-insensitively, as OPC demands: a picture whose target or
  a content type whose part name differs in letter case is no longer
  taken for dead and removed; neither is a percent-escaped target
  (`my%20image.png`). A duplicate relationship id resolves to its first
  relationship in `state` and `apply` alike.
- **Single-quoted XML attributes are read correctly.** Relationships,
  content types and the slide list are read through the DOM: a deck
  re-saved with `attr='value'` no longer gets clashing relationship ids,
  looks defective or loses its slide list.
- **Further fixes:** a hidden slide written as `show="false"` stays hidden;
  speaker notes on a deck without notes master fail with a clear
  `E_TEMPLATE`, already under `--dry-run`; new part names never clash
  with existing ones in another letter case; ink and ActiveX parts of
  removed slides are collected; `el.rm` of a SmartArt also removes its
  drawing; a slide title containing `$'` or `$&` no longer breaks the
  app properties.
- **Fix: new slides showed "the picture cannot be displayed".** A layout
  placeholder with a picture fill (e.g. the decorative circle of a
  corporate title layout) was cloned onto the new slide without its
  relationship; the slide now gets its own relationship to the picture.
- **`el.rm` removes every matching shape.** Two existing shapes of the same
  name were both addressed, but only the first one was removed.
- **`el.add` elements are rendered once per apply.** PptxGenJS (now a
  direct dependency, pinned to 3.12.0 -- the version 1.0.x bundled) builds
  all elements of an apply into one deck; each shape moves into its slide
  with its parts under fresh names. Shape names keep their `-<uuid>`
  suffix, so `el.set`/`el.rm` address them as before.
- **`apply --template` only checks the layouts.** New slides always come
  from the deck's own layouts; the seed-deck cache is gone.
- **Tests:** a golden test pins the engine results of fixed op sequences
  over all ten ops (frozen from the 1.0.11 engine), a test asserts the
  bytes of untouched slides, the semantic fuzz also checks sections and OLE
  payloads and takes `PPTC_FUZZ_ROUNDS` / `PPTC_FUZZ_SEEDS` for long runs,
  and `scripts/bench.mjs` measures a trivial apply.

## 1.0.11

- **Fix: images added in a later apply overwrote media of other slides.**
  `pptx-automizer` numbers new media `media<N>` from a count of the
  `image*` files only, so every apply re-used the same name and replaced
  an existing image (e.g. `media12.svg`); the other slide silently showed
  the new picture. The counter now starts at the highest number of any
  `image*`/`media*` file. Picture placeholder images (`pptcImage<N>`) had
  the same flaw and now continue after the existing numbers.
- **Fix: speaker notes jumped to another slide.** The pptc notes part was
  named after the slide part (`notesSlide-pptc-slide4.xml`), but slide
  parts are renumbered on every apply, so a later slide with the same
  number overwrote the notes of another slide (or the deck got stuck on
  `E_INTEGRITY` for a shared notes part). Notes parts now get the first
  free `notesSlide-pptc-<n>.xml`; replaced notes no longer leave the old
  part behind.
- **Fix: slide ids are stable now.** automizer renumbered every `sldId`
  by position on each write, so `id:` selectors silently hit another slide
  after an insert, remove or move, and section membership shifted. Kept
  slides keep their id; new and copied slides get an id above every id of
  the input deck (a removed id is never re-used). New slides join the
  section of their predecessor.
- **Fix: parts of PowerPoint-authored decks were swapped or lost.**
  Embedded OLE objects (Excel/Word) of different slides were written to
  one file named after a slide-local rel id, so every slide showed the
  last payload. Chart copies numbered their drawing and theme override
  from a count of charts and could overwrite a slide's or layout's theme
  override; SmartArt numbering had the same flaw. Each counter now starts
  above the highest number in use, and OLE embeddings get deck-unique
  names. The patched automizer internals live in
  `engine/automizer-patches.ts` and fail loudly if an upgrade removes them.
- **Fix: slide comments and theme overrides vanished on every apply.**
  The post-pass dropped every slide relationship not referenced by id in
  the slide XML; implicit ones (comments, theme override, VML drawing,
  slide update info) are kept now.
- **Embedded workbook names stay short.** automizer appended
  `-created-<n>` to the name it read, so names grew with every apply
  (about 350 characters after 35 applies); they are renamed to
  `<base><n>.xlsx`. Orphaned SmartArt, chart drawing, theme override and
  slide comment parts are garbage-collected like charts and media.
- **Fix: a fill or `el.set` could edit the wrong shape.** automizer
  addresses a shape by name and takes the first match in document order,
  group children included. A textbox named like a placeholder, or a group
  child named like the target, was edited instead. Shapes are now
  addressed by name plus occurrence, picked from the source slide: the
  placeholder with the planned idx, or the top-level shape for `el.*`.
- **`--template` must match the deck.** A seed slide binds to the deck's
  layout of the same index, and pptc never imports layouts into an
  existing deck, so a template of another design put its placeholders on
  a foreign layout. `apply --template` now fails with `E_TEMPLATE` unless
  the template's layouts (names and placeholders) equal the deck's; the
  fix is to omit `--template`.
- **Smaller fixes.** `--dry-run` now reports a missing image file
  (`E_FILE`) or an unsupported picture-placeholder format (`E_SCHEMA`)
  instead of the real apply failing in the engine; `.bmp`, `.tif`, `.emf`
  and `.wmf` placeholder images get their correct content type (they were
  registered as PNG). The `rev` token also covers speaker notes and slide
  relationships, so a notes-only change by someone else trips `--rev`.
  The seed cache is written atomically (no half-written seed for a
  concurrent pptc), keyed without the slide list (adding a slide no longer
  creates a new cache file), drops the media of removed slides, and prunes
  seeds unused for two weeks.
- **`pptx-automizer` pinned to exactly 0.9.4.** pptc patches its
  internals; a new version must be checked deliberately. A contract test
  replays the reported bug through the built bundle.
- **Skill: recovery from `E_INTEGRITY`.** SKILL.md tells the agent to
  re-read `state`, retry the ops one per apply, reach a still failing goal
  with another op, and then report what is done and what is not, quoting
  the findings. The `--template` guidance now says it is only for `new`.
- **Fix: slide links, custom shows and sections follow their slides.**
  Slide-to-slide hyperlinks (agenda/navigation, outline view) still named
  the input slide part, which after an apply holds another slide or none:
  they now point at the same slide again, and a link to a removed slide is
  dropped with its hyperlink -- also for links hosted on masters and
  layouts (action buttons), in SmartArt and in notes (a notes hyperlink to
  another slide is no longer mistaken for the notes' back-reference).
  Custom shows are re-pointed the same way
  (they dangled after every apply); `verify` reports any `r:id` in
  `presentation.xml` without a relationship. Sections stay contiguous after
  `slide.move` and `slide.copy`: moved, copied and new slides join their
  predecessor's section.
- **Fix: decks that could not be edited at all.** Every apply failed
  (`E_ENGINE`/`E_TEMPLATE`, deck untouched) on decks with: an embedded
  Excel object (Insert > Object; its `package` rel was taken for a chart),
  an externally linked picture or OLE object, SmartArt without a drawing
  part, XML parts starting with a byte-order mark (some .NET tools and six
  of PowerPoint's own themes), or absolute relationship targets
  (`/ppt/...`). `el.rm` of a picture added by `el.add` in an earlier apply
  failed the same way. All of them work now; linked targets are kept as
  they are, absolute targets are written back in relative form. `el.rm`
  now removes shapes itself (including `mc:AlternateContent` wrappers), so
  linked pictures, linked and embedded OLE objects can be removed too; the
  content guard also fingerprints linked (external) targets.
- **Self-verify checks content, not only structure.** Before writing,
  `apply` compares a fingerprint of every slide the plan keeps (speaker
  notes text, type and content hash of every related image, chart,
  workbook and embedded object) and of every layout, master and theme with
  the input deck (XML compared in canonical form). Content of another
  slide appearing or replacing content on a slide no op touched fails the
  apply with `E_INTEGRITY` (deck untouched); `details.findings` names the
  slide (`id:` and title) and what would have changed. Content that merely
  vanishes (a known engine limitation) is written and reported as warning
  `W_CONTENT_LOST`, so a deck never becomes un-editable. A media file that
  existed before the apply must also keep its bytes.
- **Fix: SmartArt, think-cell tags and picture bullets.** SmartArt keeps
  its pictures and its drawing (a widened GC on this branch had made such
  decks un-editable); shape-level `p:custDataLst` tags (think-cell) are
  restored on their shape instead of being lost or moved to the slide;
  picture bullets (`a:buBlip`) are no longer stripped. Shapes with an
  `a16:creationId` are addressed by it.

## 1.0.10

- **Removed the version banner and every update check.** The skills no
  longer run an inline `node -e` network call to the GitHub releases API
  at startup nor print a version banner (the Claude app security scan
  flags external calls from skills). `pptc update`, the daily npm registry
  check and the `update` field of the result envelope are gone, together
  with the `npm install -g` self-update. Updates reach users through the
  marketplace, a skill ZIP or `npm install -g @brusdeylins/pptc`.
  The `VERSION` sidecars stay (written by `plugin:sync`, read by the
  company marketplace build). Release steps: see DEPLOY.md.

## 1.0.9

- **Plugin manifests no longer carry a version.** `plugin.json` and
  `marketplace.json` lost their stale `version` fields (they were last set
  in 1.0.7); the skill version lives in the `VERSION` sidecars only.
- **`skill:zip` also builds the msg variant.** If `private-templates/`
  exists (or `--from <dir>`), `ppt-msg.zip` and `ppt-skills-msg-<version>.zip`
  carry the msg templates instead of the neutral one. `deploy/` is
  gitignored; the GitHub release always ships the neutral template only.
  The msg variant also stamps a `metadata:` block (owners from
  `private-templates/skill-metadata.json`, plus the skill version) into
  each SKILL.md front matter, as the company marketplace requires.
- **Security: runtime dependencies updated.** `pptx-automizer` 0.8.1 ->
  0.9.4 (drops the vulnerable `extract-zip`), `@xmldom/xmldom` 0.9.10 ->
  0.9.12 (XML injection / ReDoS fixes); `npm audit fix` also clears the
  dev-only alerts (`brace-expansion`, `fast-uri`, `postcss`,
  `source-map-js`, `vitest`). Remaining: `image-size` via `pptxgenjs`
  (ICNS/JXL/HEIF parsers, not used by pptc); no non-breaking fix exists.
  Lint, 106 tests and the bundled-engine contract pass.

## 1.0.8

- **Skill ZIP for marketplace owners is back, as ONE plugin-layout ZIP.**
  `npm run skill:zip` builds `deploy/ppt-skills-<version>.zip` with
  `skills/ppt`, `skills/ppt-prepare` and `meta/control.md`, so the skills'
  relative `../../meta/control.md` import works unchanged after the owner
  copies the folders into the company plugin. Template overlays stay in
  the downstream company repo. The same command also writes
  `deploy/ppt.zip` and `deploy/ppt-prepare.zip` (skill folder at the ZIP
  root) for upload into the Claude app; there `meta/control.md` is inlined
  into SKILL.md in place of the `@` import line.
- **`sync-versions` no longer touches plugin manifests.** The plugin
  version (`plugin.json`) belongs to the marketplace owner, since the
  plugin bundles more than these skills; the script now only writes the
  two skill `VERSION` sidecars.
- **Skills: hosts without task tools (claude.ai app) get a one-time
  roadmap at flow start** -- one line per step with its phase marker, so
  the user sees how many phases lie ahead. Static by design: printed
  once, never re-printed or ticked off (the no-fake-live-list rule
  stands); step banners and gates carry the orientation from there.

## 1.0.7 (plugin 1.0.7)

- **Fix: decks from OneDrive/SharePoint sync or PowerPoint co-authoring no
  longer fail every apply with E_INTEGRITY.** Such decks carry logically
  deleted parts under the reserved OPC folder `[trash]/` (e.g.
  `[trash]/0001.dat`) that have neither relationship nor content type by
  design; the every-part-needs-a-content-type self-check flagged them as
  "no content type". The verifier now excludes `[trash]/**` from all
  checks, and the post-pass drops these parts from the output entirely --
  OPC-conform, since PowerPoint ignores them too and re-registering a
  `.dat` default would have resurrected deleted content instead.
- **Fix: slide tags (think-cell chart links and other add-in metadata)
  survive an apply.** pptx-automizer hardcodes `p:custDataLst` and the
  `/tags` relationship as "unsupported" and strips both from every
  re-imported slide -- and since pptc rebuilds all slides per apply, one
  apply silently unlinked think-cell charts deck-wide. The session now
  snapshots each source slide's `p:custDataLst` references before the
  automizer pass and the post-pass re-attaches them with freshly minted
  relationship ids; references whose tags part vanished are dropped.
  `slide.copy` of a tagged slide clones the tags part per copy (PowerPoint
  mints an independent part per duplicate; a shared part would alias both
  slides onto one think-cell instance). Presentation-level `custDataLst`
  (think-cell workbook data) survives untouched -- now guarded by a test.
- **Fix: `pptc verify` on a non-flat OPC package (interleaved "piece"
  save, no `[Content_Types].xml`) reports a clean finding instead of
  crashing with a TypeError.**
- **Skills: user choices go through Claude Code's `AskUserQuestion` tool
  again** (reversing the 1.0.6 "harness-portable Markdown dialogs"
  decision -- the skills serve as Claude Code training examples, and an
  explicit tool name is what reliably keeps the model off plain-text
  questions). `control.md`'s Asking-the-User procedure now specifies the
  tool's fields (question ending in "?", header <= 12 chars, 2-4 options
  with label 1-5 words + trade-off description, recommended first with
  "(Recommended)", no manual "Other" -- the UI appends it, multiSelect
  only for non-exclusive choices, up to 4 bundled questions per call).
  Genuinely open questions keep the framed Markdown ask; hosts without
  the tool fall back to the numbered-options frame.
- **Skills: more native Claude Code surface.** `argument-hint` in both
  frontmatters (slash-command autocomplete); the task list chains steps
  via TaskUpdate `addBlockedBy` so the flow's order SHOWS in the UI;
  skill chaining via the Skill tool (ppt-prepare PHASE 8 hands off to
  `ppt` directly, ppt STEP 1 launches `ppt-prepare` directly);
  ppt-prepare's research rule names WebSearch/WebFetch explicitly; the
  bundled-template ask documents the 4-option dialog cap.
- **Skills: the Progress Task List teaches the task-tool conventions
  explicitly** (`plugin/meta/control.md` + both skill contracts): task
  subject in imperative form, activeForm in present continuous (e.g.
  "🔵 PHASE 1: Capture the briefing" / "Capturing the briefing"),
  completions never batched, and exactly ONE task -- the current step --
  in_progress at any time (replacing the ambiguous "move the next step
  to in_progress" clause).

## 1.0.6 (plugin 1.0.6)

Documentation/skill release -- the pptc engine is unchanged.

- **One shared `plugin/meta/control.md` for all skills** (ASE-style). The
  two per-skill near-duplicates are merged into a single, generic control
  file (tags, step banners, progress task list, stage gate); both SKILL.md
  import it via `@${CLAUDE_SKILL_DIR}/../../meta/control.md` and now carry
  their OWN specifics (phase table + markers, task-list scope, gate option
  set) in a contract block. Unification bonus: each skill gains the
  generic rule the other file had exclusively (never guess a required
  value; never batch two gates).
- **Harness-portable user dialogs.** The "Asking the User" procedure no
  longer calls host-specific selection tools (Claude Code's
  `AskUserQuestion`): choices are always rendered as a numbered Markdown
  list and the user replies with a number, a label or free text -- the
  skills behave identically in any LLM harness.
- **Per-skill ZIP distribution retired; the marketplace is the single
  channel.** A stand-alone skill folder cannot carry the shared
  control.md, and both Claude Code and the Claude app install from the
  marketplace directly. `skill:zip`/`skill:zip:internal` and
  `scripts/skill-zip.mjs` are removed; releases carry no ZIP assets;
  in-house template bundles move to the downstream company repo. The
  update banners now point at `/plugin marketplace update ppt-skill`.
- **Prompt fixes and dedup from a full prompt review.** ppt: the scoped-
  edit path (STEP 4 -> STEP 6) never Read content-rules.md -- STEP 6 now
  Reads it and the ~55 lines it had restated as compensation collapse to
  index bullets; the strict-validate branch gains the missing
  W_ELEMENT_OVERLAP remediation; STEP 7 defers to prompt-formula.md
  instead of restating it and re-reads `state --level full` explicitly.
  ppt-prepare: stray TABs inside the PHASE 7 plan template no longer leak
  into `<deck>-plan.md` (they rendered the slide headings as code blocks);
  the plan template gains a "Structural slides" section (title, agenda,
  dividers, closing had no defined place) and continuous 1-based slide
  numbering is stated; PHASE 6 defers the six layout types to
  methodology.md. References: the "only sanctioned overlay" claim now
  names the AI-note textbox; the final checklist no longer demands notes
  on self-study decks; the capacity SHORTEN-or-SPLIT rule is scoped to
  self-authored text; table-accent honors a sidecar primary-slot
  override; the AI-note wording and secondary-color rules live in ONE
  place each; methodology's code font is the template sidecar's, not "any
  monospace". The docs contract test pins the shared control.md import.

## 1.0.5 (plugin 1.0.5)

- **New lint `W_FONT_TOO_SMALL` -- explicit font sizes get a readability
  floor** (PR #4 by Michael Kagel, merged and reworked). Explicitly set
  run/element font sizes (textbox runs, shape/table/chart `fontSize`,
  placeholder runs overriding the template size) below the floor raise the
  warning; `--strict` escalates to exit 7. Footer/slide-number/date
  placeholders and prompt boxes are exempt.
- **Reworked on top of the PR:** the default floor is **8pt** (not 11) -- per
  project policy the floor is a pure legibility backstop; all sizes ABOVE it
  derive from the template (`tpl inspect` `fontSizePt`), never from pptc or
  the skill docs. content-rules.md's new element-size guidance is rewritten
  template-relative (the PR hardcoded a 14/12-13/11pt scale). `el.set` is
  linted too (the PR only covered `el.add` and fills -- an el.set could
  retext a checked element with tiny runs unchecked). A paragraph-level
  `size` next to `runs` no longer lints (the writer never renders it --
  false positive under --strict). `--min-font-pt` is also accepted by `new`
  and the quick-edit commands (the PR offered it only on `apply`, leaving
  one-shot strict builds without an escape hatch), and an empty flag value
  now fails E_USAGE instead of silently disabling the check (new `num()`
  accessor in the args parser). The default lives once
  (`DEFAULT_MIN_FONT_PT`), `ExecuteOptions.minFontPt` is required like its
  siblings, the footer-kind exemption shares one predicate with the reader
  (`isFooterKind`), and the skill's exit-7 playbook documents the new code.

## 1.0.4 (plugin 1.0.4)

- **Skill routing: reciprocal NOT-for clauses between `ppt` and `ppt-prepare`**
  (PR #5 by Milofax, reworked -- documentation only). Both skill descriptions
  now state their boundary explicitly: `ppt-prepare` excludes editing an
  EXISTING deck, `ppt` excludes a brand-new deck from just an idea. Unlike the
  PR, the trigger verbs "make" and "build" STAY in `ppt-prepare`'s description
  and `ppt`'s exclusion is stated by STATE, not verb ("when no approved
  content plan exists yet -- even if the user says build or make"), so
  idea-only prompts like "build me a PowerPoint about X" keep routing to
  `ppt-prepare`. The advertised method list shrinks to "Pyramid Principle and
  SCR narrative" (details stay in the reference docs); "slide messages"
  remains in the trigger-object list.
- **Skill docs: German "Fazit" replaced with "conclusion" throughout.** The
  PR renamed it only in `ppt-prepare`'s methodology.md; the `ppt`-side
  consumers of the same term (SKILL.md, prompt-formula.md, content-rules.md)
  are now renamed too, keeping the plan-to-build vocabulary consistent at the
  handoff.
- **Neutral-template label corrected at every site.** The bundled fallback
  carries a legacy Office-style palette (accent1 `4F81BD`), not Microsoft's
  current default theme; the sidecar body (as in the PR), its heading and the
  two claims in `ppt`/SKILL.md STEP 2 now all say "Office-style fallback
  theme" instead of "Microsoft's default Office design".

## 1.0.3 (plugin 1.0.3)

- **`apply` no longer un-hides hidden slides.** Every apply rebuilds the slide
  list through `pptx-automizer`, which drops the `show="0"` attribute (`p:sld`
  root -- PowerPoint's "Hide Slide") on every slide. pptc carried no notion of
  it, so a single edit silently made *all* hidden slides visible. The read model
  now carries `hidden` per slide, and the post-pass re-applies `show="0"` to
  every slide that was hidden, untouched slides included -- so visibility
  round-trips losslessly. `state` reports `hidden: true` on hidden slides (all
  levels; `[hidden]` in `--plain`).
- **`slide.fill` / `slide.add` can hide or show a slide.** A new optional
  `hidden` boolean on the fill payload deliberately sets visibility:
  `"hidden": true` hides ("Hide Slide"), `false` shows, omitted leaves the
  current state untouched. Builds on the visibility preservation above.
- **Skill docs: prose `&` replaced with the word "and".** The `&` character in
  skill markdown caused downstream ampersand-handling problems; the skill text
  now spells it out (English skills -> "and"). Documentation only; the `pptc`
  CLI is unchanged (republished at 1.0.3 to keep engine, plugin and bundle in
  lockstep).
- **Docs and drift-guards from an architecture/docs review.** ARCHITECTURE.md
  corrects its layer diagram (engine depends on core, not the other way
  round), lists the previously missing modules (`engine/verify.ts` among
  them) and documents the self-verify step and slide visibility in the
  `apply` data flow. `pptc help state` now mentions the `hidden` report. The
  docs contract test additionally pins every fill-payload field to README and
  `help ops`, and `engine/post.ts` / `engine/verify.ts` carry an explicit
  lockstep note tying their repair-trigger lists together.

## 1.0.2 (plugin 1.0.2)

- **`ppt` skill: no longer builds silently on the neutral default template.**
  When the only bundled template is the neutral Office fallback, STEP 2 now
  ASKS (via the Asking-the-User procedure) whether to build on that default or
  supply a corporate template -- a `.potx`/`.pptx` path or a directory to
  scan -- instead of using the generic design and merely informing afterwards.
  A single bundled *corporate* template (internal build) is still used
  directly. Skill-only change; the `pptc` CLI is unchanged (republished at
  1.0.2 to keep engine, plugin and bundle in lockstep).

## 1.0.1 (plugin 1.0.1)

- **`state --level full` now returns enough to recreate styled content without
  unzipping the deck.** Two read-model additions:
  - a picture shape carries its media file name (`image`, e.g. `image11.png`),
    resolved from the blip `r:embed` relationship;
  - a text body with explicit run formatting carries its `paragraphs[]` /
    `runs[]` -- per-run `font`, `size`, `bold`, `italic`, `color` -- and the
    structure round-trips straight back into `slide.fill`.

  Plain uniform text stays lean (no `paragraphs`; the flat `text` already says
  everything). This closes the last cases -- monospace code blocks and image
  references -- where an agent had to drop to raw XML, so the `state` help no
  longer over-promises "never a need to unzip".


## 1.0.0 (plugin 1.0.0)

First stable release. No code change over 0.11.3 -- this marks the surface as
settled and the two skills as production-ready. What 1.0 stands for:

- **Deterministic PPTX engine (`pptc`):** one atomic write path, schema-
  validated ops, optimistic locking, and a self-checking post-pass that refuses
  to emit a deck PowerPoint would ask to repair (`verify` is green by
  construction).
- **Self-contained decks:** `slide.add` needs no template on an existing deck
  (it seeds from the deck's own layouts), and the deck carries its own setup as
  custom document properties -- hand a `.pptx` to someone else and the skill
  keeps working, no side files.
- **Two skills, one flow:** `ppt-prepare` plans the story (Pyramid/MECE/SCR,
  headline titles) and hands a single plan file to `ppt`, which builds it
  deterministically and writes color-faithful image prompts.
- **Portable everywhere:** runs in Claude Code and on claude.ai. Gates use the
  native selection box where present and a clean Markdown dialog otherwise;
  the progress task list is host-conditional; skills announce their version and
  check GitHub for updates.
- **Consistent, teachable output:** one clean-Markdown style across every
  user-facing template, and the skills model the control-tag DSL they teach.


## 0.11.3 (plugin 0.11.3)

- **Consistent "clean Markdown" look for all skill output.** One visual style
  (icon + bold label, `·` separator, a thin `────` rule to open a section, `›`
  before a prompt line; no drawn boxes) now governs every user-facing
  template in both skills -- the version banner, the step/phase banner, the
  Asking-the-User dialog, the gate checkpoint (`◆ Checkpoint` with `✅`/`⬜`
  criteria), the `ppt` report (ruled header + 🗂/🎨/🛡/📋 lines) and the image-
  prompt mirror (`🎨 Image prompt · slide … · role …`). The style is documented
  centrally in each `meta/control.md`. Behaviour unchanged; the data plan file
  stays plain for clean parsing.
- **Consistency: `VERSION` at the skill root for both skills.** `ppt`'s
  `VERSION` moved out of `scripts/` to the skill root, matching `ppt-prepare`,
  so both read `<skill-dir>/VERSION` uniformly and `scripts/` holds only the
  bundle. `plugin:sync`, the startup banner paths and the bundle contract test
  updated accordingly.


## 0.11.2 (plugin 0.11.2)

- **Routing: a NEW deck starts with `ppt-prepare`, not `ppt`.** "Create a deck
  about X" was matching `ppt` (which built immediately, skipping the
  story-first planning). The skill descriptions are re-scoped: `ppt-prepare`
  now owns "create / make / plan a new presentation" (the entry point) and
  `ppt` owns "build from an approved plan / edit an existing deck". As a safety
  net, when `ppt` is invoked for a brand-new deck from only an idea/topic (no
  plan), it now OFFERS to plan with `ppt-prepare` first instead of building
  blindly.
- **Fix: the STEP 3 style pick no longer dangles on claude.ai.** Presenting
  the full style catalog ended on a bare colon (no answerable question) where
  no selection box exists. That path now routes through the central "Asking
  the User" procedure and must end with a concrete question ("Which image
  style? Reply with a name from the list above").
- **Control-tag audit: the skills practice what they teach.** Both SKILLs are
  meant to model the control-tag DSL, but several branch chains and case lists
  in the `<flow>` were still written as prose ("If / Else if / Else", "for
  change decks ... for analytical decks", per-placeholder "→" cases). They are
  now expressed with `<if>/<elseif>/<else>` (e.g. ppt STEP 2 template choice,
  STEP 4 routing, STEP 6 conditional ops, STEP 7 placeholder cases;
  ppt-prepare PHASE 1 entry, PHASE 3 sparkline, PHASE 7 notes, PHASE 8
  platform). All "selection box" mentions now route through the single "Asking
  the User" procedure. Behaviour is unchanged; the prompts are just
  consistent with what the deck teaches.


## 0.11.1 (plugin 0.11.1)

- **Fix: gates work on claude.ai (no selection-box tool).** The Stage Gate
  required the host's selection box (AskUserQuestion) and forbade prose, but
  the claude.ai web chat has no such tool -- so a gate ended on a bare colon
  with no answerable question and the flow stalled. Both skills now share one
  central **"Asking the User"** procedure in `meta/control.md` (pattern
  borrowed from ASE's `ase-dialog`): use the selection box where the host has
  one, otherwise render a numbered Markdown dialog, wait, and map the reply
  (number / label / free text) back to an option -- never ending a turn on a
  half-asked question. Every `<gate/>` routes through it. The Progress Task
  List is likewise host-conditional: skipped (not faked as text) where no
  task-list facility exists.


## 0.11.0 (plugin 0.11.0)

- **Skills announce their version and check for updates.** On first activation
  in a conversation, `ppt` and `ppt-prepare` now print a one-line version
  banner (read from their bundled `VERSION`) and run a best-effort check
  against the GitHub releases of `Brusdeylins/ppt-skill`; when a newer release
  exists they add a single "update available" line (npm for the CLI / re-upload
  the ZIP or update the plugin for the skill). The check uses Node's `fetch`
  with a 3s timeout and degrades silently offline -- it never gates or delays
  the work. `ppt-prepare` now carries its own `VERSION` file (written by
  `plugin:sync` alongside `ppt`'s), and the bundle contract test asserts both.


## 0.10.1 (plugin 0.10.1)

- **Fix: `state` now emits `customProps`.** 0.10.0 read custom document
  properties into the model but the `state` command dropped them from its JSON
  envelope, so a skill calling the CLI never saw them -- defeating the
  self-describing-deck feature end to end. The command now includes
  `result.customProps`. (The round-trip test exercised `readDeckState`
  directly and missed the gap; a test now asserts the command envelope.)


## 0.10.0 (plugin 0.10.0)

**Self-contained decks** -- a deck now carries everything a skill needs to keep
working on it, so one person can hand a `.pptx` to another and the skill picks
up seamlessly, with no side files:

- **Seed-from-deck: `slide.add` no longer needs `--template` on an existing
  deck.** `new` already bakes the full template (masters, layouts, theme) into
  every deck and the post-pass never garbage-collects layouts, so pptc now
  derives its seed (one slide per layout) from the deck's OWN embedded layouts.
  A template is needed only to CREATE a deck (`new`) or to introduce a layout
  the deck does not already carry. This also removes a latent mismatch: layout
  addressing already read the deck's layouts, while the seed came from the
  external template -- now both come from the same source.
- **Custom document properties: `meta.props` gains a `custom` map.** Arbitrary
  name/value pairs are written to `docProps/custom.xml` (with the content-type
  override and package relationship wired idempotently, so `verify` stays clean
  and re-applies never duplicate). PowerPoint preserves them across edit/save,
  so they travel inside the file. `state` now returns them as `customProps`.
- **Skills `ppt` + `ppt-prepare`:** `ppt` persists its setup (image style,
  info-graphic style, deck language, title, topic) INTO the deck as custom
  properties (`pptcImageStyle`, `pptcInfoStyle`, `pptcDeckLang`, `pptcTitle`,
  `pptcTopic`) and reads them back from `state` -- the deck is self-describing,
  the separate `<deck>.md` sidecar is no longer required. `slide.add` guidance
  updated: no `--template` needed for an existing deck.
- **`ppt-prepare` hands off a SINGLE file.** The deck setup (language, title,
  topic) now rides in the plan's header, so PHASE 8 writes only
  `<deck>-plan.md` -- the separate seeded sidecar is gone. On claude.ai, where
  each skill runs in its own non-shared sandbox, `ppt` now asks the user to
  attach the plan instead of silently building without it; README documents
  the platform difference.


## 0.9.1 (plugin 0.9.1)

Review fixes to the `ppt-prepare` and `ppt` skill prompts (no engine change):

- `ppt-prepare` PHASE 5 renamed **"Titles" → "Slide Headlines"** and reworded
  throughout: it produces one on-slide **headline per content slide**, NOT the
  single presentation/deck title (that is `ppt`'s deck-setup job). Removes the
  ambiguity that led the skill to set the deck title instead of per-slide
  headings.
- `ppt-prepare` PHASES 7–8: the final plan is now **assembled and written
  VERBATIM** from the approved Phase 5 headlines and Phase 6 content. Assembly
  only — no re-summarizing or re-densifying (densification closes in Phase 4).
  Fixes Phase 8 re-condensing content instead of carrying Phase 6 over.
- `ppt-prepare` PHASE 6 + methodology: removed the **"bullets + image is the
  default"** framing. The six content types (key-message, bullets + image,
  table, chart, code block, SVG graphic) are now chosen by FIT to the message
  — **no type is the default** — fixing the skill's bias toward bullets+image.
- `ppt` STEP 6: **preserve approved wording — do not rewrite the plan.** When a
  ppt-prepare plan or the user supplies a slide's content, it is placed
  verbatim; paraphrasing, summarizing or shortening it (e.g. to fit placeholder
  capacity) now requires **explicit user confirmation** rather than happening
  as a silent build-time side effect.


## 0.9.0 (plugin 0.9.0)

Quality milestone: engine and plugin versions realigned to **0.9.0**. Rolls up
all the work previously tracked here as 0.2.16.


- Skill `ppt`: **show the full style catalog at the STEP 3 style gate.** The
  catalog has 10 image + 8 info-graphic styles, but a selection box lists only
  4 -- the skill now presents EVERY style (with its "Best for" note) as a
  readable message first, then takes the pick via the box ("Other" free-text)
  or free text, instead of silently offering a curated few.
- Skill `ppt`: brought the command reference **up to date with the pptc surface** --
  added `tpl validate` (STEP 2 now validates the chosen template before building,
  exit 7 on a fail-grade issue) and noted that `state --level full` returns table
  geometry/cells/colWidths and autoshape preset/fill/border/font, so existing
  tables and native diagrams can be recreated/edited round-trip without raw XML.
- Packaging: the **internal skill build now REPLACES the neutral default
  template** instead of bundling it alongside. `skill:zip:internal` (and
  `--from`) drops `assets/neutral-template.pptx` when it overlays corporate
  templates, so an in-house package ships **only** your templates (no generic
  Office fallback to pick by accident); the public `skill:zip` still ships the
  neutral default. `ppt` STEP 2 template selection is now count-based (one →
  use it; several → menu), no longer assuming a neutral default is present.
- Skills `ppt` + `ppt-prepare`: **self-study / teaching decks skip speaker
  notes** -- a deck read without a presenter must be self-contained, so the
  explaining text lives ON the slide (Phase 6), not in a notes pane no reader
  opens. `ppt-prepare` PHASE 7 omits the per-slide notes line for the teaching
  genre; `ppt` writes no `notes` for a self-study deck.
- Skill `ppt-prepare`: **teaching / explanatory deck genre** added to the
  methodology (the original was decision-deck-centric). Genre is *derived from
  the presentation type* (a "teaching" type → explanatory deck), NOT a new
  question or phase. The methodology now flags, per phase, where teaching
  diverges: a **learning objective** instead of a decision asked for (CTA
  optional), a **worked-example spine** with rising-complexity staging as an
  alternative to pure SCR, and **preempting known confusions** (disambiguation
  slide / clarification callout) beside the jargon test.
- Skills `ppt` + `ppt-prepare`: **two content capabilities the engine already
  had but the skills never offered** (gap found against the original m4a
  methodology). (1) **Charts** are now a first-class content type -- quantitative
  data (trends, magnitudes, parts of a whole) plans/builds as a native, data-bound
  `el.add` chart instead of a hand-drawn SVG; added to the `ppt-prepare` layout
  vocabulary and methodology, and to `ppt`'s STEP 6 build rules. (2) **Inserting a
  user-provided image** -- `ppt` STEP 7 now has an explicit branch to place an image
  the user supplies (`slide.fill image` / `el.add image`) instead of only writing a
  generation prompt; the "no image generation" non-goal now clarifies insertion is
  allowed.
- **Toolchain bumped to current majors** (dev-only -- no runtime change): TypeScript
  6.0, ESLint 10.5 (now needs `@eslint/js` as an explicit devDependency), `@types/node`
  26, plus vitest 4.1.9 and typescript-eslint 8.61.1 patches. Lint, type-check, build and
  all 73 tests pass. The runtime dependencies (`pptx-automizer`, `pptxgenjs`,
  `@xmldom/xmldom`, `jszip`, `zod`) were already on their latest published versions.
- **`state --level full` introspection** (read-plane completeness): the shape
  model now exposes what was previously only reachable by unzipping the OOXML.
  Tables report their **`frame`** (the graphicFrame's `p:xfrm`, previously
  `null`) and **`colWidths`** alongside the existing cell matrix; autoshapes
  report **`shape`** (preset geometry), **`fill`**, **`border`**, **`borderPt`**,
  **`fontSize`**, **`fontColor`** and **`fontFace`** (theme colors resolved) --
  the read mirror of el.add's write vocabulary. This lets an agent re-create or
  modify a styled table/diagram from `state` alone, without reading raw XML.
- Engine **architecture**: moved the two leaf modules `cli/args.ts` and
  `core/errors.ts` into the `infra` foundation (`infra/args.ts`,
  `infra/errors.ts`). This removes the real `cli` ⇄ `commands` package cycle
  (commands no longer import *up* into `cli` for the arg parser) and the
  `infra` → `core` upward dependency (the error taxonomy now lives in the
  foundation everyone imports *downward*), so the code finally matches the
  strictly-downward layer model documented in `ARCHITECTURE.md`. Pure internal
  relocation -- no CLI, exit-code or ops-schema change. Also tabled the missing
  exit code **8 (`E_INTEGRITY`)** in the README.
- Skills `ppt` + `ppt-prepare`: both `SKILL.md` now **import** their
  `meta/control.md` eagerly via `@${CLAUDE_SKILL_DIR}/meta/control.md` (the
  control-tag conventions were previously only referenced in prose, so they
  could be skipped). README and `plugin/README.md` updated to document **both**
  shipped skills (the plugin was renamed `powerpoint` -> `ppt`, and
  `ppt-prepare` is now shipped, not "future").
- Skills `ppt` + `ppt-prepare`: **control-tag cleanup** so each `meta/control.md`
  is genuinely self-contained (as it claims). Defined the previously
  undocumented `<objective>` tag; added the optional `<step condition="...">`
  attribute (the task-list prose already assumed skippable steps); and added
  `<define>`/`<expand>` for reusable blocks so `<template>` is now **output
  only**. The two `SKILL.md` no longer overload the self-closing `<template/>`
  as a back-reference -- repeated formats use `<define>`/`<expand>`, one-shot
  output stays an inline `<template>`.
- Skill `ppt`: **header cleanup + alignment** with `ppt-prepare` -- the
  copyright moved out of the YAML front-matter into an HTML comment, and the
  front-matter now sets `user-invocable`, `disable-model-invocation`,
  `model: opus` and `effort: high` (a gated/looped skill needs high effort or
  gates get skipped).
- Skills `ppt` + `ppt-prepare`: **prose trimmed for fewer prompt tokens**
  without behavior change -- removed text that the now-imported
  `meta/control.md` already defines, collapsed the repeated
  `node .../pptc.mjs` prefix in the command reference into a single lead-in,
  and tightened verbose rules. No instruction, gate, quality criterion or
  image-prompt rule was dropped.
- Skill `ppt-prepare`: **split the final phase** -- PHASE 7 is now "Speaker
  Notes & Q&A" (produce notes, Q&A and assemble the plan), and the hand-off
  is its own **PHASE 8: Handoff** with a delivery selection box: *Save &
  finish* (the `<deck>-plan.md` is the deliverable) vs. *Save & hand off to
  `ppt`* (also seed the deck sidecar and point the user to the build). Eight
  phases total; the phase-marker table covers PHASE 4–8.
- Skill `ppt-prepare`: new ground rule **"never guess content -- research,
  then ask"**: on an unclear fact or content gap, do not invent it; where web
  research helps, research first and present the findings as the selection-box
  options, never a silent guess.
- Skills `ppt` + `ppt-prepare`: the reference-files rule now just points at the
  `references/` directory and states the **lazy-load** convention (each step's
  `Read …` line pulls in only what it needs) instead of cataloguing every file
  -- the per-step `Read` lines are the single source. The `ppt` style-catalog
  re-read moved from the catalogue into STEP 7 so nothing was lost.

## 0.2.15 (plugin 0.2.20)

- New command **`pptc verify <deck> [--strict]`**: checks a finished deck
  against every known PowerPoint "repair" trigger and reports the findings
  (`--strict` makes any finding exit 8). The validation now SHIPS in the
  engine (`src/engine/verify.ts`), so it travels with the skill bundle and
  runs on any machine -- the skill verifies its own deliverable instead of
  the user discovering corruption in PowerPoint.
- Engine: **`apply` self-verifies its output before writing**. The post-pass
  repairs the known triggers; if any survive, the apply fails atomically with
  the new `E_INTEGRITY` (exit 8) and the deck is left untouched -- a corrupt
  `.pptx` is never written.
- Skill `ppt`: STEP 6 verifies every write and STEP 8 runs a final integrity
  gate; the report now carries an integrity line. The validator is now a
  single source of truth shared by the engine and the test suite, and a new
  **bundle-sync contract test** fails if the skill's embedded engine drifts
  from the built one (forgetting `npm run plugin:sync` no longer ships a stale
  engine to fresh machines).
- Engine **fix (repair prompt)**: `apply` now prunes **dangling `/slide`
  relationships** from `presentation.xml.rels`. pptx-automizer mints a
  fresh `…-created` slide relationship on every re-import but wires only
  one into the `sldIdLst`; the rest piled up pointing at parts that still
  exist (so the existing dead-target sweep missed them) until a
  thousand-strong rels file made PowerPoint demand a repair on open. The
  post-pass now drops every `/slide` rel no `<p:sldId>` references, and the
  integrity validator fails on any such dangling rel.
- Engine **fix (repair prompt)**: the post-pass now enforces a **1:1
  slide ↔ notesSlide** mapping. The pptc notes part name is derived from the
  slide part basename, but automizer renumbers slide parts across applies,
  so a stale notes rel could leave two slides pointing at one notesSlide
  (which carries a single back-reference) -- invalid, and a repair trigger.
  Shared pptc notes parts are now cloned so each slide owns its notes; the
  integrity validator fails on any notesSlide referenced by more than one
  slide.
- Engine **fix (repair prompt)**: the post-pass now keeps
  **`docProps/app.xml`** in sync with the actual slides. automizer writes
  that extended-properties part once and does not grow its slide list on a
  later apply, so a deck that gained slides ended up declaring fewer than it
  had (`<Slides>`, the slide-title `HeadingPairs` count and the
  `TitlesOfParts` list) -- another repair trigger. The slide count, the
  slide-title group and the title list are rewritten from the real slides;
  the integrity validator fails on a stale count or a `HeadingPairs` /
  `TitlesOfParts` size mismatch.

## 0.2.14 (plugin 0.2.19)

- Engine: `tpl describe` now also reports the capacity of the **title**
  placeholder (`~N lines of ~M chars`), so action titles can be written
  against a real budget instead of overflowing silently.
- Engine: the capacity estimate subtracts a **~10% safety buffer**, so
  authored text lands with headroom rather than at the very edge (bold or
  wide title faces overflow before the raw geometric fit).
- Skill `ppt`: `content-rules.md` documents the title-capacity budget and
  the `W_TEXT_OVERFLOW` consequence; both skills keep a **Progress Task
  List** (the flow's phases/steps shown as a live task list).
- New skill **`ppt-prepare`**: a story-first, gated content-planning
  process (7 phases — briefing, core message, storyline, slide messages,
  titles, content & layout, speaker notes) that produces an approved
  per-slide plan and hands it to `ppt`. Its methodology fixes the layout
  vocabulary (key-message = one short sentence; bullets + image; table;
  code block in a monospace face; SVG graphic; tables/SVG on blank
  layouts; closing = 1-2 words).

## 0.2.13 (plugin 0.2.18)

- Engine: the `img.prompts` box header now states the picture
  placeholder's aspect ratio (`IMAGE PROMPT · <ratio>`), derived from the
  geometry; the ratio is no longer written into the prompt text (so it
  cannot nudge the image model) and the redundant `idx` was dropped.
- Skill and plugin renamed `powerpoint` -> `ppt` (to match `pptc`); the
  marketplace stays `ppt-skill`, install is now
  `/plugin install ppt@ppt-skill`. The plugin is a container for multiple
  skills (a content-prep `ppt-prepare` skill is planned).
- The skill discovers its OWN bundled templates: when no template is named
  it scans `assets/` and offers a choice if more than the neutral default
  was packaged in.
- Packaging: `npm run skill:zip` builds an upload-ready, self-contained
  skill ZIP (folder at the ZIP root) under `deploy/` for claude.ai web
  upload. `skill:zip:internal` / `skill:zip -- --from <dir>` overlay your
  own company templates from a git-ignored source -- never committed,
  never part of a public release.
- Style gate hardened: image/info-graphic styles are NEVER inferred from
  topic or tone; the skill presents the catalog menu and blocks slide
  creation until both are chosen (a gate separate from the outline gate).
- Style catalog expanded (pencil sketch, comic, watercolor, cinematic,
  duotone, blueprint, low-poly, ... with "best for" guidance), and step
  banners are phase-colored (analyze vs. write).
- Skill safety rules: prompt boxes are additive and a generated image is
  never deleted or overwritten as a side effect; a removed prompt box is
  the normal post-generation state and is re-created on request.
- README restructured: a dedicated "Packaging & Distribution" chapter and
  a "claude.ai (web)" install path for non-developers.

## 0.2.12 (plugin 0.2.17)

- Documentation sync: README and `--help` now cover the 0.2.9-0.2.11
  features (`W_ELEMENT_OVERLAP`, picture-placeholder `overlays`); the
  README gained a "PowerPoint Skill" section with install instructions
  and the plugin ships its own README. A new doc-sync contract test
  fails the build when any command, op, lint code or the skill install
  goes undocumented.

## plugin 0.2.16 (CLI unchanged at 0.2.11)

- Image-prompt phrasing rules (research-backed, Google docs): overlay
  regions are expressed as negative space ("vast empty canvas creating
  significant negative space"), never explained with typographic
  vocabulary (title/footer/caption trigger pseudo-text rendering);
  prompts end with "No text. No letters. No symbols." unless text is
  deliberately embedded as a short quoted string.

## 0.2.11 (plugin 0.2.15)

- Picture-placeholder overlay report: `tpl inspect` exposes per picture
  placeholder which text shapes sit on top and where (`overlays`, region
  relative to the image: "bottom area, left part"); `tpl describe`
  narrates it ("keep these regions calm in images"). The skill turns
  every overlay into an image-prompt clause so covered regions stay calm
  and free of relevant detail.

## plugin 0.2.14 (CLI unchanged at 0.2.10)

- Plugin-root `bin/pptc`: a thin PATH wrapper around the bundle in
  `skills/powerpoint/scripts/` -- `pptc <command>` works in the user's
  shell while the plugin is enabled. The skill keeps invoking the
  explicit scripts path (deterministic in every install variant).

## 0.2.10 (plugin 0.2.13)

- Engine fix (repair trigger): the post-pass relationship-id counter now
  starts above every `rIdPptc` left by earlier applies -- re-wiring
  hyperlinks (e.g. refilling a placeholder that contains links) used to
  collide with ids from the previous apply, producing duplicate
  relationship ids. Existing duplicates self-heal on the next apply;
  the integrity validator now checks rel-id uniqueness.
- Plugin: the bundled CLI moved from `skills/powerpoint/bin/` to
  `skills/powerpoint/scripts/` -- `scripts/` is the documented
  supporting-file convention, and `bin/` officially denotes the
  plugin-root PATH directory.

## plugin 0.2.12 (CLI unchanged at 0.2.9)

- "Placeholders first" rule: text content always goes into layout
  placeholders via slide.fill (rich text covers monospace, sizes,
  colors, hyperlinks); el.add is reserved for tables/charts/shapes/
  images/connectors and sanctioned overlays.

## 0.2.9 (plugin 0.2.11)

- New lint `W_ELEMENT_OVERLAP`: an `el.add` element that covers a
  text-bearing shape (placeholders incl. the footer/slide-number area,
  textboxes, tables, charts) is reported with the covered shape's name;
  `--strict` escalates to exit 7. Prompt boxes and picture areas are
  exempt; shapes removed earlier in the same ops document do not count.
- Reader: layout placeholders without their own geometry now inherit
  the master's matching placeholder frame -- capacity and overlap lint
  work on inheritance-based templates (e.g. Office default); layouts
  expose the reserved footer/slide-number/date frames.
- Plugin: element-placement rule (never cover text fields) and the
  concurrent-edit protocol (fresh `state` before every write, exit-6
  recovery: re-read, re-verify targets, rebuild, retry once).

## 0.2.8 (plugin 0.2.10)

- The image-prompt box label is English ("IMAGE PROMPT"); the box
  border, the schema error example and the default chart palette use
  neutral Office colors instead of leftover corporate values.

## plugin 0.2.9 (CLI unchanged at 0.2.7)

- Deck sidecar: the skill persists the deck setup (title, topic, deck
  language, image and info-graphic style, template notes) in a
  `<deck>.md` next to the deck and restores it when reopening -- the
  deck's memory across sessions.

## 0.2.7 (plugin 0.2.8)

- English throughout: the `tpl describe` narration (suitability hints,
  positions, capacities -- previously German), all help/README examples
  and the skill's output templates are now English. Deck content and
  user-facing skill responses still follow the deck/user language;
  German strings remain only as deliberate language examples and
  unicode-escaping test data.

## 0.2.6 (plugin 0.2.7)

- Detailed CLI help: every command documented with options and an
  example (`pptc help <command>`), plus the topics `help ops` (the
  write API: ops document anatomy, all ops with payload sketches) and
  `help selectors`. `--help`/`-h` anywhere prints plain text -- humans
  typing --help never see the JSON envelope.
- README: "The Ops Document" section explaining structure, fill
  payloads, expectRev and the recommended agent loop; --plain/--help
  console examples.

## 0.2.5 (plugin 0.2.6)

- Sections handling: `new` strips the template's PowerPoint sections
  (they only group the stripped example slides); `apply` prunes section
  slide references whose slide was removed, so user-created sections
  survive edits without stale refs. Integrity validator checks section
  references.
- `--plain` extended to all read commands: `help`, `state`, `tpl list`
  and `tpl validate` join `tpl describe` (readable text instead of the
  JSON envelope; write commands stay envelope-only).

## 0.2.4 (plugin 0.2.5)

- `tpl describe --plain` prints the raw Markdown without the JSON
  envelope -- a human console escape hatch (agents keep the envelope).

## plugin 0.2.4 (CLI unchanged at 0.2.3)

- The skill bundles a NEUTRAL fallback template (Microsoft's default
  Office design, same provenance as the test fixture) with a sidecar:
  used when the user names no template, always announced as the neutral
  default with a hint that a corporate template can be supplied instead.
  No corporate material involved.

## 0.2.3

- Engine: two more repair triggers eliminated -- (1) `CT_Presentation`
  element order is normalized in the seed builder (notesMaster/handout
  id lists must precede `sldIdLst`; sloppy templates violate this),
  (2) charts, embeddings and media are garbage-collected: automizer
  duplicates chart parts and accumulates stale slide relationships on
  every re-apply (1 chart became 64 across 6 applies); unused slide
  rels are pruned and unreachable assets removed. This also closes the
  documented "media of removed slides remains" limitation.
- Integrity validator: new checks for presentation element order and
  orphan chart/embedding/media parts; stress suite asserts exactly one
  chart part survives repeated applies.
- Test fixture: presentation element order fixed.

## 0.2.2

- Engine: sweep stale and duplicate content-type overrides (another
  PowerPoint "repair" trigger) -- in the post-pass after every apply and
  in the seed builder, so templates carrying override debris of their own
  produce clean decks; `removeParts` now strips ALL matching overrides.
- Tests: new file-integrity validator (`test/util/integrity.ts`) asserting
  every written deck against the known repair triggers -- well-formed XML,
  unique shape ids, no dead relationship targets, no dead/duplicate
  content-type overrides, full content-type coverage, resolvable sldIds;
  wired into the integration, elements and contract suites.
- Test fixture: removed phantom slideMaster2/3 overrides from
  `neutral-template.pptx`.
- Plugin: element slides (tables/charts/shapes via `el.add`) always use
  the blank-role layout (title + empty surface), never layouts with text
  placeholders in the content area.

## 0.2.1

- Plugin: the skill no longer bundles a template -- it works exclusively
  with external `.potx`/`.pptx` templates (path, directory scan with
  selection menu, or explicit ask). Template-specific knowledge lives in
  a sidecar Markdown next to the template file.

## 0.2.0

- Engine fixes (PowerPoint "repair" triggers): drop stale presentation
  relationships after re-apply slide renames, re-point notesSlide
  back-references at the renamed parent slide, and make `cNvPr` shape
  ids unique per slide.
- Built slides now keep the layout's footer, slide-number and date
  placeholders with their content (footer text, `slidenum` field), so
  decks show footer and page number like PowerPoint-inserted slides.
- Decks built from templates saved in master/layout view now open in
  normal view (`lastView` stripped); seed format bumped to 4.
- Claude Code plugin: new `plugin/skills/powerpoint` skill (template-aware
  deck building plus color-faithful image prompts) with bundled `pptc.mjs`,
  marketplace/plugin manifests and the `plugin:sync` npm script.
- Docs: full per-command CLI reference in the README plus an
  "Architecture in a Nutshell" section (automizer / PptxGenJS / zip
  post-pass); ARCHITECTURE.md covers the repair-cleanup duties.

## 0.1.0

Initial release.

- Kernel CLI: `tpl list/describe/inspect/validate`, `state`, `new`, `apply`,
  `schema`, `update`, `help` plus the micro-edit sugar commands
  `text`, `note`, `footer`, `rm`, `move`.
- Ops vocabulary: `slide.add/fill/rm/move/copy`, `el.add/set/rm`,
  `img.prompts`, `meta.props` -- validated by Zod, planned as a whole,
  applied atomically.
- Template intelligence: `tpl describe` derives layouts, ASCII minimaps,
  semantic positions, text capacities and image aspect ratios generically
  from OOXML geometry.
- Determinism: stable slide ids and title selectors, `$ref` for new slides,
  `rev` tokens with optimistic locking, exit codes per error class,
  capacity lint with `--strict`.
- Engine: pptx-automizer + PptxGenJS interop with on-demand seed decks per
  template (content-hash cached) and a zip-level post-pass for notes,
  footers, backgrounds, placeholder images, hyperlinks and properties.
