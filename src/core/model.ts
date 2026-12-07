/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/model: the engine-free domain model of pptc. These types describe
**  decks, slides, placeholders and layouts as plain data. No OOXML or
**  engine types ever appear above this layer.
*/

import type { AnimTarget, ElementAddress } from "../schema/payloads.js"

/**  Geometry of a box on a slide, in inches (origin: top-left of the slide).  */
export interface Frame {
    /**  distance from the left slide edge  */
    x: number
    /**  distance from the top slide edge  */
    y: number
    /**  box width  */
    w: number
    /**  box height  */
    h: number
}

/**  Semantic kind of a placeholder, normalized from the OOXML `type` attribute.  */
export type PlaceholderKind =
    | "title" | "subtitle" | "body" | "picture" | "footer" | "slideNumber" | "date" | "other"

/**  placeholder kinds of the footer band -- their small text is by design
     (footer scale), so capacity/font lints and content fills skip them  */
export const isFooterKind = (kind: PlaceholderKind): boolean =>
    kind === "footer" || kind === "slideNumber" || kind === "date"

/**  A placeholder as defined on a slide layout (or instantiated on a slide).  */
export interface Placeholder {
    /**  OOXML placeholder index (`idx` attribute, 0 for the title)  */
    idx: number
    /**  normalized placeholder kind  */
    kind: PlaceholderKind
    /**  shape name as shown in PowerPoint's selection pane  */
    name: string
    /**  resolved geometry in inches, null if fully inherited and unresolvable  */
    frame: Frame | null
    /**  estimated text capacity, null for non-text placeholders  */
    capacity: TextCapacity | null
    /**  text shapes overlapping this PICTURE placeholder: image prompts
         must keep these regions calm (text sits on top)  */
    overlays?: { name: string, region: string }[]
    /**  fraction (0..1) of this PICTURE placeholder's area covered by the
         overlapping text shapes (union, overlap-safe). High coverage
         (about 0.65 or more) marks a true BACKGROUND image: the prompt carries
         no text and keeps one even tone so the overlay text stays legible.
         Undefined for non-picture placeholders or when nothing overlaps.  */
    coverage?: number
}

/**  Estimated text capacity of a text placeholder.  */
export interface TextCapacity {
    /**  approximate number of text lines that fit the box  */
    lines: number
    /**  approximate number of characters per line  */
    charsPerLine: number
    /**  font size in points the estimate is based on  */
    fontSizePt: number
}

/**  One slide layout of a template, fully resolved for description and lint.  */
export interface Layout {
    /**  zero-based layout index in slide-master order (stable address)  */
    index: number
    /**  layout name as defined in the template  */
    name: string
    /**  placeholders in document order, footer/slide-number/date excluded  */
    placeholders: Placeholder[]
    /**  frames of footer/slide-number/date placeholders (overlap lint)  */
    reserved: Frame[]
}

/**  Template-wide data extracted from a .potx/.pptx file.  */
export interface TemplateInfo {
    /**  slide size in inches  */
    slideSize: { w: number, h: number }
    /**  major (heading) and minor (body) theme font names  */
    fonts: { major: string, minor: string }
    /**  theme color map: scheme name to RRGGBB hex  */
    colors: Record<string, string>
    /**  all layouts in slide-master order  */
    layouts: Layout[]
    /**  the master's drawing guides in inches: horizontal guide Y-positions
         and vertical guide X-positions (sorted). Absent when the template
         defines none. Use them to place `el.add` elements on the template's
         own grid instead of guessing coordinates.  */
    guides?: { horizontal: number[], vertical: number[] }
    /**  the clean content rectangle (inches): the largest body placeholder
         snapped to the nearest guides -- the target frame for an `el.add`
         table/textbox/diagram on a title-only layout. Absent when neither a
         body placeholder nor guides are available.  */
    contentArea?: Frame
}

/**  A gradient (read model) in the form el.add and slide.fill take it:
     stops with their positions in percent (and a transparency when one
     is not opaque), colours as RRGGBB; `type` radial, a linear one's
     `angle` when not 90.  */
export interface GradientInfo {
    stops: { color: string, pos: number, transparency?: number }[]
    type?: "radial"
    angle?: number
}

/**  A fill or outline colour (read model): RRGGBB or a gradient;
     mirrors el.add / el.set `fill` and `border`.  */
export type FillInfo = string | { gradient: GradientInfo }

/**  A shadow (read model, an outer shadow); mirrors el.add / el.set
     `shadow` in its object form.  */
export interface ShadowInfo { blurPt: number, distPt: number, angle: number, color: string, transparency?: number }

/**  A glow (read model); mirrors el.add / el.set `glow`.  */
export interface GlowInfo { color: string, sizePt: number, transparency?: number }

/**  A shape found on an existing slide (read model).  */
/**  One styled text run (read model). Mirrors the run vocabulary of a
     slide.fill / el.add `runs[]` entry, so a run read here passes straight
     back as a write input.  */
export interface RunInfo {
    /**  run text  */
    text: string
    /**  typeface (a:latin) when set on the run; pass as a run `font`  */
    font?: string
    /**  font size in points when set on the run; pass as a run `size`  */
    size?: number
    /**  bold when set on the run  */
    bold?: boolean
    /**  italic when set on the run  */
    italic?: boolean
    /**  underlined when set on the run (any underline style)  */
    underline?: boolean
    /**  font color RRGGBB (theme colors resolved) when set on the run  */
    color?: string
    /**  the text's gradient when the run is filled with one  */
    gradient?: GradientInfo
    /**  struck through when set on the run  */
    strike?: boolean
    /**  raised (positive baseline) when set on the run  */
    superscript?: boolean
    /**  lowered (negative baseline) when set on the run  */
    subscript?: boolean
    /**  highlight color RRGGBB (theme colors resolved) when set on the run  */
    highlight?: string
    /**  click target when the run is a link: the URL, or `slide:id:N` for
         a jump to another slide of the deck  */
    hyperlink?: string
    /**  character spacing in pt when the run sets one (`spc`); mirrors a
         run `charSpacing`  */
    charSpacing?: number
    /**  capitals when the run sets them (`all`, `small`); mirrors a run
         `caps`  */
    caps?: "all" | "small"
    /**  text language when the run sets one other than the element's
         (`lang` of the shape: its first run's), e.g. an English term in
         German text; pass as a run `lang`  */
    lang?: string
}

/**  One paragraph of a text body (read model), its runs in order. Mirrors a
     slide.fill / el.add paragraph object.  */
export interface ParaInfo {
    /**  the runs of this paragraph in order (empty for a blank line)  */
    runs: RunInfo[]
    /**  indent level (a:pPr lvl) when greater than 0  */
    level?: number
    /**  only when the paragraph sets a bullet explicitly: true (a:buChar),
         "number" (a:buAutoNum), false (a:buNone); omitted when inherited  */
    bullet?: boolean | "number"
    /**  space before / after the paragraph in pt when set in points  */
    spaceBefore?: number
    spaceAfter?: number
    /**  line spacing as a multiple when set in percent  */
    lineSpacing?: number
    /**  left indent in inches when set and not 0 (`marL`); mirrors a
         paragraph `indent`  */
    indent?: number
    /**  first-line indent in inches when set and not 0 (`indent`,
         negative: hanging); mirrors a paragraph `firstLine`  */
    firstLine?: number
    /**  tab stops when set (`a:tabLst`); mirror a paragraph `tabs`  */
    tabs?: { pos: number, align?: "center" | "right" | "decimal" }[]
}

/**  Direction of text that does not run horizontally (read model), as
     el.add writes it: `rotate90` (vert), `rotate270` (vert270), `stacked`
     (wordArtVert).  */
export type TextDirectionInfo = "rotate90" | "rotate270" | "stacked"

/**  One shape on a slide as the reader exposes it: identity, classification,
     geometry and -- depending on the shape kind -- text, table, style or
     media facts. The per-slide unit of the `state` read model.  */
export interface ShapeInfo {
    /**  shape name (selection pane)  */
    name: string
    /**  OOXML shape id within the slide  */
    id: number
    /**  shape classification  */
    type: "placeholder" | "textbox" | "picture" | "table" | "chart" | "shape" | "connector" | "group" | "other"
    /**  placeholder idx if the shape is a placeholder, otherwise null  */
    placeholderIdx: number | null
    /**  placeholder kind if the shape is a placeholder, otherwise null  */
    placeholderKind: PlaceholderKind | null
    /**  geometry in inches, null when inherited from the layout  */
    frame: Frame | null
    /**  rotation in degrees (clockwise) when the shape is rotated; mirrors
         el.add / el.set `frame.rotation`  */
    rotation?: number
    /**  alt text (`cNvPr@descr`) and title (`cNvPr@title`) when set;
         mirror el.add / el.set `altText` and `title`  */
    altText?: string
    title?: string
    /**  click target of the whole element when set: the URL, or
         `slide:id:N` for a jump to another slide; mirrors el.add / el.set
         `hyperlink`  */
    hyperlink?: string
    /**  plain text content, paragraphs joined by newlines, null if none  */
    text: string | null
    /**  table cell texts (rows x cols) when the shape is a table  */
    table?: string[][]
    /**  column widths in inches for a table shape; pass back as el.add
         `colWidths`  */
    colWidths?: number[]
    /**  row heights in inches for a table shape, as the table sets them;
         0 is an automatic row (PowerPoint fits it to its text)  */
    rowHeights?: number[]
    /**  merged cells of a table shape (0-based grid row/col of the cell's
         top-left corner, header row 0) with their spans; the covered cells
         read as "" in `table`. Mirrors el.add cell `colspan`/`rowspan`.  */
    merges?: { row: number, col: number, rowspan: number, colspan: number }[]
    /**  true when the table's first row is a header row (PowerPoint's
         Header Row option, `firstRow`; el.add sets it for `headers`):
         el.set `addRows` cannot insert above it  */
    headerRow?: boolean
    /**  the table style of a table shape (`a:tableStyleId`): its name
         when built in or defined by the deck, else its GUID; mirrors
         el.add / el.set table `style`  */
    style?: string
    /**  the table style options a table shape has on (`a:tblPr`
         attributes; the others are off); mirrors el.add / el.set
         table `banding`  */
    banding?: { firstRow?: true, lastRow?: true, firstCol?: true, lastCol?: true, bandRow?: true, bandCol?: true }
    /**  table cells with a solid fill of their own (grid row/col, RRGGBB,
         theme colors resolved; transparency in percent when it has one);
         mirrors el.add / el.set cell `fill`  */
    cellFills?: { row: number, col: number, fill: string, transparency?: number }[]
    /**  table cells whose text does not run horizontally (grid row/col);
         mirrors el.add cell `textDirection`  */
    cellTextDirections?: { row: number, col: number, textDirection: TextDirectionInfo }[]
    /**  text direction of a shape's body when not horizontal; mirrors
         el.add `textDirection`  */
    textDirection?: TextDirectionInfo
    /**  vertical anchoring of a shape's text when set; mirrors el.add
         `valign`  */
    valign?: "top" | "middle" | "bottom"
    /**  inner text margin in inches when set: one value for all sides or
         [l, t, r, b] (unset sides at PowerPoint's default); mirrors el.add
         `margin`  */
    margin?: number | [ number, number, number, number ]
    /**  the format of the updating date the shape shows (its first date
         field, `datetime1` ... `datetime13`, `datetime`): the date
         placeholder of a slide whose date updates; a fixed date is plain
         text. Mirrors slide.fill `date: {format}`  */
    dateFormat?: string
    /**  text columns of a shape's body when more than one (`numCol`)
         and the gap between them in inches when set (`spcCol`); mirror
         el.add / el.set `columns` and `columnGap`  */
    columns?: number
    columnGap?: number
    /**  line end decorations of a line or connector (headEnd/tailEnd) when
         set; mirror el.add connector `startArrow`/`endArrow`  */
    startArrow?: string
    endArrow?: string
    /**  dash style of the outline when it is not solid (`dash`, `dot`,
         `longDash`, `sysDot`, ...); mirrors el.add / el.set `dash`  */
    dash?: string
    /**  the ends of a connector glued to elements (`a:stCxn`/`a:endCxn`):
         the element by its address -- its name, a group's child by its
         path -- and the side of its connection site (`site`: the site
         index when it is no side's); mirror el.add connector `from`/`to`  */
    from?: GlueInfo
    to?: GlueInfo
    /**  the path of a connector (`straight`, `elbow`, `curved`); mirrors
         el.add connector `route`  */
    route?: "straight" | "elbow" | "curved"
    /**  the address of a group's child: the names from the top-level
         group down to it (el.set / el.rm `name`)  */
    path?: string[]
    /**  a group's children in stacking order, their frames on the slide  */
    children?: ShapeInfo[]
    /**  a mirrored group (its children's frames are mirrored with it)  */
    flipH?: true
    flipV?: true
    /**  preset autoshape geometry (rect, roundRect, diamond, ...) when the
         shape carries an `a:prstGeom`; pass back as el.add `shape` to recreate  */
    shape?: string
    /**  fill when present: a solid color RRGGBB (theme colors resolved)
         or a gradient; mirrors el.add `fill`  */
    fill?: FillInfo
    /**  transparency of the solid fill in percent when it has one (its
         color's `a:alpha`); mirrors el.add / el.set `transparency`  */
    transparency?: number
    /**  outline color when present: RRGGBB (theme colors resolved) or a
         gradient; mirrors el.add `border` (a connector's `color`)  */
    border?: FillInfo
    /**  outline width in points when present; mirrors el.add `borderPt`  */
    borderPt?: number
    /**  shadow and glow when the element has them (its effect list);
         mirror el.add / el.set `shadow` and `glow`  */
    shadow?: ShadowInfo
    glow?: GlowInfo
    /**  corner radius of a rounded shape in inches (`full`: the half of
         its shorter side) when it sets one; mirrors el.add / el.set
         `radius`  */
    radius?: number | "full"
    /**  font size in points of the first text run when present; mirrors
         el.add `fontSize`  */
    fontSize?: number
    /**  font color RRGGBB of the first text run when present; mirrors
         el.add `fontColor`  */
    fontColor?: string
    /**  typeface of the first text run when present; pass it as the `font` of
         a slide.fill / el run to preserve it (e.g. a monospace code block)  */
    fontFace?: string
    /**  language of the first text run (shape or table cell) when set, e.g.
         "de-DE"; mirrors el.add `lang`  */
    lang?: string
    /**  the focus of a picture's crop when it is off the centre: the
         point of the image (0..1) its crop keeps visible, read from a
         crop that cuts one axis (as el.add `fit: "crop"` and picture
         placeholders cut); mirrors el.add / el.set / slide.fill `focus`  */
    focus?: { x: number, y: number }
    /**  media file name under ppt/media for a picture shape, e.g.
         "image11.png", resolved from the blip r:embed relationship; absent
         for non-picture shapes and for placeholders with no image filled  */
    image?: string
    /**  rich text as paragraphs and runs. Present at the 'full' read level
         only when the body carries explicit run formatting (a per-run font,
         size, bold or italic) -- e.g. a monospace code block or an emphasized
         word. The structure round-trips into slide.fill / el run inputs, so a
         styled body can be recreated without reading raw XML. Omitted for
         plain uniform text, where the flat `text` already suffices.  */
    paragraphs?: ParaInfo[]
    /**  the data of a chart as its part caches it (the numbers PowerPoint
         shows); mirrors el.add / el.set chart `data`  */
    chart?: ChartInfo
    /**  a SmartArt graphic (type `other`): its layout (the last segment of
         the layout's id, e.g. `default`, `process1`) and its nodes in
         order with their text and level (0: top level) -- text.replace
         changes them  */
    smartArt?: { layout?: string, nodes: { text: string, level: number }[] }
}

/**  A slide's own background (read model), in the form slide.fill
     `background` takes, colours as RRGGBB: a colour, a picture (its media
     file name, fit and an off-centre crop's focus), a gradient (stops
     with positions in percent; `type` radial, a linear one's `angle`
     when not 90); `other` names a fill pptc does not write (`theme`: a
     theme background style, `pattFill`, ...)  */
export type BackgroundInfo =
    | { color: string }
    | { image?: string, fit: "crop" | "stretch" | "tile", focus?: { x: number, y: number } }
    | { gradient: GradientInfo }
    | { other: string }

/**  One glued end of a connector (read model): the element and the side
     (or site) it is glued to.  */
export interface GlueInfo {
    /**  the element's address: its name, a group's child by its path  */
    el: string | string[]
    /**  the side of the connection site, when the site is a side's  */
    side?: "top" | "right" | "bottom" | "left"
    /**  the connection site index, when it is no side's  */
    site?: number
}

/**  The data of a chart (read model): its type and, in el.add's
     vocabulary, the categories and series -- `values` per series, or `x`,
     `y` (and bubble `size`) on a scatter or bubble chart. A point the
     chart leaves empty reads as null.  */
export interface ChartInfo {
    /**  chart type in el.add naming (`column`, `barStacked`, `line`,
         `pie`, `doughnut`, `area`, `radar`, `scatter`, `bubble`, ...): the
         type of its first series -- a series of a combination chart
         plotted as another type names its own (`type`)  */
    type: string
    /**  category labels (the first level of multi-level categories)  */
    categories?: (string | number)[]
    /**  true when the categories have several levels (el.set `data`
         keeps them: it cannot give `categories`)  */
    multiLevel?: true
    /**  the series in their plot order  */
    series: ChartSeriesInfo[]
}

/**  One series of a chart (read model).  */
export interface ChartSeriesInfo {
    name: string
    values?: (number | null)[]
    x?: (number | null)[]
    y?: (number | null)[]
    size?: (number | null)[]
    /**  the series' type when it is not the chart's (a combination
         chart: `column`, `line`, `area`, ...); mirrors el.add / el.set
         series `type`  */
    type?: string
    /**  `secondary` when the series is plotted against the secondary
         value axis; mirrors el.add / el.set series `axis`  */
    axis?: "secondary"
}

/**  A placeholder as a layout change (`slide.fill` `layout`) matches it:
     its OOXML type and idx. Planner facts of the read model, not part of
     the `state` output.  */
export interface PlaceholderSlot {
    /**  OOXML `type` of the `p:ph` (`obj` when absent)  */
    type: string
    /**  OOXML `idx` (0 when absent)  */
    idx: number
}

/**  The footer-band placeholder types: footer, slide number and date.  */
export type BandType = "ftr" | "sldNum" | "dt"

/**  A footer-band placeholder of a layout (planner facts of the read
     model, not part of the `state` output).  */
export interface BandSlot {
    /**  OOXML placeholder type  */
    type: BandType
    /**  shape name -- the name its copy carries on a slide  */
    name: string
    /**  resolved geometry in inches, null when unresolvable  */
    frame: Frame | null
}

/**  A top-level placeholder of a slide as a layout change sees it.  */
export interface SlideSlot extends PlaceholderSlot {
    /**  shape name  */
    name: string
    /**  what it shows: text, a picture (a picture or a picture-filled
         shape), a table, a chart, another graphic (SmartArt, media, ...);
         null when it is empty (PowerPoint shows the layout's prompt)  */
    content: "text" | "picture" | "table" | "chart" | "graphic" | null
}

/**  The font size and alignment of a shape's text as the text box
     estimate takes them: the largest size of its runs (pt; 18 when it
     inherits every one) and the alignment of its paragraphs (left when
     one inherits it, null when they differ).  */
export interface TextFacts {
    sizePt: number
    align: "left" | "center" | "right" | null
}

/**  One slide of an existing deck (read model).  */
export interface SlideInfo {
    /**  stable OOXML slide id from `p:sldIdLst` (canonical address)  */
    id: number
    /**  zero-based position in the deck  */
    index: number
    /**  slide title (text of placeholder idx 0), null if empty  */
    title: string | null
    /**  name of the layout this slide uses  */
    layoutName: string
    /**  zero-based layout index in the deck's master, -1 if unresolvable  */
    layoutIndex: number
    /**  all shapes on the slide  */
    shapes: ShapeInfo[]
    /**  speaker notes text, null if none  */
    notes: string | null
    /**  the speaker notes as paragraphs and runs, only when they carry
         formatting (a run's font, size, bold, italic, colour, ..., a
         bullet, a level); mirrors slide.add / slide.fill `notes` given as
         paragraphs. Absent for plain notes, where `notes` says it all  */
    notesParagraphs?: ParaInfo[]
    /**  true when the slide is hidden ("Hide Slide" in PowerPoint, the
         `show="0"` attribute on the `<p:sld>` root); preserved across edits  */
    hidden: boolean
    /**  archive part path of the slide (engine address, e.g. "ppt/slides/slide3.xml")  */
    part: string
    /**  name of the PowerPoint section the slide belongs to, null when the
         deck has no sections (or none lists the slide)  */
    section: string | null
    /**  the top-level placeholders in document order (graphic frames
         included), for a layout change; not part of the `state` output  */
    slots?: SlideSlot[]
    /**  how the text of each textbox and autoshape (at every depth) lies,
         by shape id, as the engine's text box estimate reads it: its
         largest font size and its paragraphs' alignment (for the lints
         of the planner); not part of the `state` output  */
    textFacts?: Record<number, TextFacts>
    /**  the slide's animations, absent when it has none  */
    animations?: SlideAnimations
    /**  the slide's transition, absent when it has none  */
    transition?: TransitionInfo
    /**  the slide's own background, absent when it shows its layout's  */
    background?: BackgroundInfo
    /**  the slide's review comments in their order (comment.add `replyTo`
         counts in it), absent when it has none  */
    comments?: CommentInfo[]
}

/**  One review comment of a slide (read model), in the vocabulary of
     comment.add: its author, text and replies; `created` as the file
     stores it; `resolved` when marked done; `legacy` for a classic
     comment (PowerPoint 2019 and earlier: no replies, no status).  */
export interface CommentInfo {
    author: string
    initials?: string
    text: string
    created?: string
    resolved?: true
    legacy?: true
    replies?: CommentReplyInfo[]
}

/**  One reply to a review comment (read model).  */
export interface CommentReplyInfo {
    author: string
    initials?: string
    text: string
    created?: string
}

/**  A slide's transition (read model), in the form slide.fill
     `transition` takes it (fields at their default left out). A
     transition the catalogue does not know carries `type: "unknown"` and
     its effect element (`effect`, e.g. `p14:prism`). `sound` and
     `effect` are read only: leave them out when passing the form back.  */
export interface TransitionInfo {
    type: string
    dir?: string
    /**  Morph: what morphs  */
    by?: "object" | "word" | "char"
    /**  seconds, when not the transition's own  */
    duration?: number
    /**  the advance when not on click only: `click: false`, `after`
         seconds  */
    advance?: { click?: false, after?: number }
    /**  the transition plays a sound (pptc keeps it, sets none)  */
    sound?: true
    /**  the effect element of a transition the catalogue does not know  */
    effect?: string
}

/**  One effect of a slide's animations (read model), in the form
     anim.set takes it (fields at their default left out). An effect the
     catalogue does not know carries `effect: "unknown"` and its preset;
     `type` is then the preset class as written when it is none of the
     four types.  */
export interface AnimStepInfo {
    target: AnimTarget
    type: string
    effect: string
    dir?: string
    start: "click" | "with" | "after"
    /**  seconds (an effect with a duration of its own)  */
    duration?: number
    delay?: number
    repeat?: number | "indefinite"
    rewind?: true
    autoReverse?: true
    color?: string
    amount?: number
    path?: string
    /**  a motion path at one speed (`linear`); absent: smooth start and
         end (the catalogue's own) or another smoothing  */
    ease?: "linear"
    /**  the preset of an effect the catalogue does not know  */
    preset?: { class: string, id: number, subtype: number }
}

/**  The animations of a slide (read model): the main sequence and the
     interactive sequences, each started by a click on its trigger
     element, as anim.set takes them.  */
export interface SlideAnimations {
    main: AnimStepInfo[]
    triggers: { click: ElementAddress, steps: AnimStepInfo[] }[]
}

/**  One PowerPoint section of a deck (read model): `p14:section` in the
     presentation's extension list.  */
export interface DeckSection {
    /**  section name as shown in PowerPoint  */
    name: string
    /**  section id (a GUID in braces)  */
    id: string
    /**  sldIds of its slides in section order  */
    slideIds: number[]
}

/**  Complete read model of a deck, the agent's source of truth.  */
export interface DeckState {
    /**  absolute path of the deck file  */
    file: string
    /**  revision token (content hash) for optimistic locking  */
    rev: string
    /**  slide size in inches  */
    slideSize: { w: number, h: number }
    /**  all slides in presentation order  */
    slides: SlideInfo[]
    /**  PowerPoint sections in deck order, empty when the deck has none  */
    sections: DeckSection[]
    /**  custom document properties (name→value) carried inside the .pptx
         (docProps/custom.xml) -- the deck's self-describing memory, e.g. the
         image/info-graphic style the skill chose. Empty when none are set.  */
    customProps: Record<string, string>
    /**  every placeholder of each layout (footer band included), by
         layout index, for a layout change; not part of the `state` output  */
    layoutSlots?: PlaceholderSlot[][]
    /**  the footer-band placeholders of each layout, by layout index:
         what a slide.fill footer, slideNumber or date clones onto a slide
         (the planner's band model); not part of the `state` output  */
    layoutBands?: BandSlot[][]
    /**  the table styles the deck defines (ppt/tableStyles.xml), GUID and
         name, and the GUID of its default style (new tables in
         PowerPoint), when it has them  */
    tableStyles?: { id: string, name: string }[]
    defaultTableStyle?: string
}

/**
 *  Deterministic shape name of a placeholder on a seed slide. Seed slides are
 *  pptc's own artifact, so placeholder names are normalized -- fills address
 *  them independently of how the template names its shapes.
 *
 *  @param idx - OOXML placeholder idx
 *  @returns the normalized shape name
 */
export const seedPlaceholderName = (idx: number): string => `PptcPh-${idx}`

/**  EMU (English Metric Units) per inch, the OOXML length base unit.  */
export const EMU_PER_INCH = 914400

/**
 *  Convert EMU to inches, rounded to two decimals for stable output.
 *
 *  @param emu - length in English Metric Units
 *  @returns length in inches
 */
export const emuToInch = (emu: number): number =>
    Math.round((emu / EMU_PER_INCH) * 100) / 100

/**
 *  Convert inches to EMU.
 *
 *  @param inch - length in inches
 *  @returns length in English Metric Units
 */
export const inchToEmu = (inch: number): number =>
    Math.round(inch * EMU_PER_INCH)
