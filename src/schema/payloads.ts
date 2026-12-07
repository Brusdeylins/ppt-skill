/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  schema/payloads: Zod schemas for the JSON payload building blocks shared
**  by several ops (rich text, tables, charts, free elements). These schemas
**  are the single source of truth: they validate at runtime, generate the
**  TypeScript types via z.infer, and feed the `pptc schema` command.
*/

import { z } from "zod"

/**  theme color slots a color field may name instead of a hex value  */
export const SCHEME_COLORS = [
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "tx1", "tx2", "bg1", "bg2", "dk1", "lt1", "dk2", "lt2", "hlink", "folHlink"
] as const

/**  a theme color slot name  */
export type SchemeColor = typeof SCHEME_COLORS[number]

/**
 *  Whether a (validated) color names a theme slot rather than a hex value.
 *
 *  @param color - a color as validated by ColorSchema
 *  @returns true for a theme color slot
 */
export const isSchemeColor = (color: string): color is SchemeColor =>
    (SCHEME_COLORS as readonly string[]).includes(color)

/**
 *  The position of the first character of a string that a PowerPoint file
 *  (XML 1.0) cannot store: a C0 control but tab, line feed and carriage
 *  return, the noncharacters U+FFFE/U+FFFF or a lone surrogate.
 *
 *  @param s - the string
 *  @param lineBreaks - whether a vertical tab passes (text: a line break)
 *  @returns the index of the character, -1 when every character is storable
 */
export const xmlIllegalAt = (s: string, lineBreaks: boolean): number => {
    for (let i = 0; i < s.length; i++) {
        const c = s.charCodeAt(i)
        if (c < 0x20) {
            if (c !== 0x09 && c !== 0x0A && c !== 0x0D && !(lineBreaks && c === 0x0B))
                return i
        }
        else if (c >= 0xD800 && c <= 0xDBFF) {
            const next = s.charCodeAt(i + 1)
            if (!(next >= 0xDC00 && next <= 0xDFFF))
                return i
            i++
        }
        else if ((c >= 0xDC00 && c <= 0xDFFF) || c === 0xFFFE || c === 0xFFFF)
            return i
    }
    return -1
}

/**
 *  A character as Unicode names it ("U+000B").
 *
 *  @param code - the UTF-16 code unit or code point
 *  @returns the U+ notation
 */
export const unicodeName = (code: number): string =>
    `U+${code.toString(16).toUpperCase().padStart(4, "0")}`

/**  the refinement of every string that ends up in the deck: characters
     XML cannot store fail validation, a vertical tab only passes in text,
     where it is a line break inside the paragraph (`a:br`)  */
const xmlChars = (lineBreaks: boolean) => (v: string, ctx: z.RefinementCtx): void => {
    const at = xmlIllegalAt(v, lineBreaks)
    if (at < 0)
        return
    const code = v.charCodeAt(at)
    ctx.addIssue({ code: "custom", message: code === 0x0B
        ? `contains a vertical tab (${unicodeName(code)}) at position ${at}: a line break is only allowed in text`
        : `contains the character ${unicodeName(code)} at position ${at}, which a PowerPoint file (XML 1.0) cannot store` })
}

/**  a string written into the deck (names, alt texts, properties, chart
     labels): no character XML cannot store  */
export const XmlStringSchema = z.string().superRefine(xmlChars(false))

/**  a text written into the deck as runs: as XmlStringSchema, but a
     vertical tab is a line break inside the paragraph (`a:br`)  */
export const TextStringSchema = z.string().superRefine(xmlChars(true))

/**  6-digit hex color, with or without leading `#`, normalized to RRGGBB --
     or a bare theme color slot (`accent1`, `tx1`, `dk2`, ...), written as
     a theme reference that follows the template's color scheme  */
export const ColorSchema = z
    .string()
    .regex(new RegExp(`^(#?[0-9a-fA-F]{6}|${SCHEME_COLORS.join("|")})$`),
        "expected a 6-digit hex color like '#1F4E79' or a theme color "
        + `(${SCHEME_COLORS.join(", ")})`)
    .transform((s) => isSchemeColor(s) ? s : s.replace("#", "").toUpperCase())

/**  Geometry of a box in inches; `x`/`y` are required, size may be omitted.  */
export const FrameSchema = z.object({
    x: z.number().min(0),
    y: z.number().min(0),
    w: z.number().positive().optional(),
    h: z.number().positive().optional(),
    rotation: z.number().min(-360).max(360).optional()
}).strict()

/**  A partial frame for `el.set`: the given keys move, resize or rotate
     the element, the others keep their value (inches, degrees). `w` or
     `h` 0 is for a horizontal or vertical line or connector only (el.set
     checks the element type).  */
export const FramePatchSchema = z.object({
    x: z.number().min(0).optional(),
    y: z.number().min(0).optional(),
    w: z.number().min(0).optional(),
    h: z.number().min(0).optional(),
    rotation: z.number().min(-360).max(360).optional()
}).strict().refine((f) => Object.values(f).some((v) => v !== undefined), "a frame needs at least one of x, y, w, h, rotation")

/**  The keywords of a crop focus and the point each names (0..1 of the
     image's width and height).  */
export const FOCUS_POINTS = {
    center: { x: 0.5, y: 0.5 }, top: { x: 0.5, y: 0 }, bottom: { x: 0.5, y: 1 }, left: { x: 0, y: 0.5 }, right: { x: 1, y: 0.5 },
    topLeft: { x: 0, y: 0 }, topRight: { x: 1, y: 0 }, bottomLeft: { x: 0, y: 1 }, bottomRight: { x: 1, y: 1 }
} as const

/**  Which part of an image stays visible when it is cropped to cover a
     frame of another aspect: a keyword (`center`, `top`, `bottomLeft`,
     ...) or a point `{x, y}` of the image (0..1 from its left and top
     edge) -- the overhang is cut so that the point lies as centred as
     the image allows (default: the centre).  */
export const FocusSchema = z.union([ z.enum(Object.keys(FOCUS_POINTS) as [ keyof typeof FOCUS_POINTS, ...(keyof typeof FOCUS_POINTS)[] ]),
    z.object({ x: z.number().min(0).max(1), y: z.number().min(0).max(1) }).strict() ])

/**
 *  The point of a crop focus.
 *
 *  @param focus - a keyword or a point
 *  @returns the point (0..1 of the image)
 */
export const focusPoint = (focus: z.infer<typeof FocusSchema>): { x: number, y: number } =>
    typeof focus === "string" ? FOCUS_POINTS[focus] : focus

/**  Text language as a BCP 47 tag ("de-DE", "en-US") -- PowerPoint's
     proofing and hyphenation language of the text.  */
export const LangSchema = z
    .string()
    .regex(/^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*$/, "expected a language tag like 'de-DE' or 'en-US'")

/**  Direction of the text in a box or table cell: `rotate90` runs top to
     bottom (`vert`), `rotate270` bottom to top (`vert270`), `stacked`
     stacks the letters (`wordArtVert`).  */
export const TextDirectionSchema = z.enum(["horizontal", "rotate90", "rotate270", "stacked"])

/**  Vertical anchoring of text in its box or cell.  */
export const ValignSchema = z.enum(["top", "middle", "bottom"])

/**  The number of text columns of a box (`a:bodyPr numCol`).  */
export const TextColumnsSchema = z.number().int().min(1).max(16)

/**  The gap between the text columns of a box in inches (`spcCol`).  */
export const ColumnGapSchema = z.number().min(0).max(50)

/**  Inner text margin in inches: one value for all sides or `[l, t, r, b]`.  */
export const MarginSchema = z.union([
    z.number().min(0),
    z.tuple([z.number().min(0), z.number().min(0), z.number().min(0), z.number().min(0)])
])

/**  a slide link: `slide:` and a slide selector (`$ref`, `id:N`,
     `title:...`, `index:N`), resolved after the whole ops document  */
export const SLIDE_LINK = /^slide:(id:\d+|title:.+|index:\d+|\$[A-Za-z][A-Za-z0-9_-]*)$/

/**  the URL check of a hyperlink that is no slide link  */
const UrlSchema = z.string().url()

/**  Click target of a run, shape or picture: a URL, or a jump to a slide
     of the deck (`slide:$ref`, `slide:id:256`, `slide:title:Agenda`,
     `slide:index:2`).  */
export const HyperlinkSchema = z.string()
    .describe("a URL (https://...) or a slide link: slide:$ref, slide:id:256, slide:title:Agenda, slide:index:2")
    .superRefine((v, ctx) => {
        if (v.startsWith("slide:") ? !SLIDE_LINK.test(v) : !UrlSchema.safeParse(v).success)
            ctx.addIssue({ code: "custom", message: "expected a URL or a slide link like 'slide:$ref', 'slide:id:256', "
                + "'slide:title:Agenda' or 'slide:index:2'" })
    })
    /*  a URL is written into the relationships; a slide link only selects  */
    .superRefine((v, ctx) => xmlChars(v.startsWith("slide:"))(v, ctx))

/**  Transparency of a solid fill in percent: 0 opaque, 100 invisible
     (written as the color's `a:alpha`).  */
export const TransparencySchema = z.number().min(0).max(100)

/**  One colour stop of a gradient: its colour, its position in percent
     along the gradient (default: evenly spaced) and its transparency in
     percent (default: opaque).  */
export const GradientStopSchema = z.object({
    color: ColorSchema,
    pos: z.number().min(0).max(100).optional(),
    transparency: TransparencySchema.optional()
}).strict()

/**  A gradient (`a:gradFill`): `stops` of two to ten colours, `type`
     linear -- the default -- at an `angle` in degrees (90: top to
     bottom, 0: left to right) or radial from the centre.  */
export const GradientSchema = z.object({
    stops: z.array(GradientStopSchema).min(2).max(10),
    type: z.enum([ "linear", "radial" ]).optional(),
    angle: z.number().min(0).max(359.99).optional()
}).strict().refine((g) => g.angle === undefined || g.type !== "radial", { message: "a radial gradient takes no 'angle'",
    path: [ "angle" ] })
    .refine((g) => {
        const known = g.stops.flatMap((s) => s.pos === undefined ? [] : [ s.pos ])
        return known.every((p, i) => i === 0 || (known[i - 1] as number) <= p)
    }, { message: "the stops' positions rise along the gradient", path: [ "stops" ] })

/**  a gradient  */
export type Gradient = z.infer<typeof GradientSchema>

/**
 *  The stops of a gradient at their positions: the first at 0 and the
 *  last at 100 unless given, a stop without a position spread evenly
 *  between its neighbours.
 *
 *  @param stops - the stops as given
 *  @returns the stops, each with its position in percent
 */
export const gradientStops = (stops: Gradient["stops"]): (Gradient["stops"][number] & { pos: number })[] => {
    const pos = stops.map((s) => s.pos ?? null)
    pos[0] ??= 0
    pos[pos.length - 1] ??= 100
    for (let i = 1; i < pos.length - 1; i++)
        if (pos[i] === null) {
            const next = pos.findIndex((p, k) => k > i && p !== null)
            const a = pos[i - 1] as number
            const b = pos[next] as number
            pos[i] = Math.round((a + (b - a) / (next - i + 1)) * 100) / 100
        }
    return stops.map((s, i) => ({ ...s, pos: pos[i] as number }))
}

/**  A fill or line colour: a solid colour (hex or theme slot) or a
     gradient (`{ gradient }`).  */
export const FillSchema = z.union([ ColorSchema, z.object({ gradient: GradientSchema }).strict() ])

/**  a fill or line colour  */
export type Fill = z.infer<typeof FillSchema>

/**  the solid colour of a fill, null for a gradient  */
export const solidOf = (fill: Fill | undefined): string | null =>
    typeof fill === "string" ? fill : null

/**  A shadow behind an element (`a:outerShdw`): `soft` (6 pt blur, 3 pt
     down right, the theme's `dk1` at 60 % transparency), `none` (an
     el.set removes it), or its own `blurPt`, `distPt`, `angle` (degrees,
     the direction it falls: 45 down right), `color` and `transparency`
     -- the ones not given as `soft`.  */
export const ShadowSchema = z.union([ z.enum([ "soft", "none" ]), z.object({
    blurPt: z.number().min(0).max(100).optional(),
    distPt: z.number().min(0).max(100).optional(),
    angle: z.number().min(0).max(359.99).optional(),
    color: ColorSchema.optional(),
    transparency: TransparencySchema.optional()
}).strict() ])

/**  a shadow  */
export type Shadow = z.infer<typeof ShadowSchema>

/**  A glow around an element (`a:glow`): its `color` (default the
     theme's `accent1`), `sizePt` (default 8) and `transparency` (default
     60); `none` (an el.set removes it).  */
export const GlowSchema = z.union([ z.literal("none"), z.object({
    color: ColorSchema.optional(),
    sizePt: z.number().positive().max(150).optional(),
    transparency: TransparencySchema.optional()
}).strict() ])

/**  a glow  */
export type Glow = z.infer<typeof GlowSchema>

/**  The shapes whose corners take a `radius` (rounded, or snipped for
     `snip1Rect`).  */
export const ROUNDED_SHAPES = [ "roundRect", "round1Rect", "round2SameRect", "snip1Rect" ] as const

/**  The corner radius of a rounded shape: inches -- the same on any size
     of the shape --, or `full` (the short side's half: a pill).  */
export const RadiusSchema = z.union([ z.number().min(0).max(50), z.literal("full") ])

/**  The design styles of free elements, built from the template's theme
     colours: `card` (gradient accent1 to accent2, rounded corners on a
     rounded shape, soft shadow), `pill` (a rounded shape fully rounded,
     gradient left to right), `glass` (the text colour, nearly
     transparent, fading out; a hairline of it), `heading-rule` (a line
     or connector: a 2 pt gradient accent1 to accent2), `plain` (none: no
     deck default style).  */
export const DESIGN_STYLES = [ "card", "pill", "glass", "heading-rule", "plain" ] as const

/**  a design style  */
export type DesignStyle = typeof DESIGN_STYLES[number]

/**  The design style of a textbox, shape or connector.  */
export const DesignStyleSchema = z.enum(DESIGN_STYLES)

/**  Character-level formatting shared by paragraphs and runs.  */
const fontProps = {
    bold: z.boolean().optional(),
    italic: z.boolean().optional(),
    underline: z.boolean().optional(),
    strike: z.boolean().optional(),
    superscript: z.boolean().optional(),
    subscript: z.boolean().optional(),
    size: z.number().positive().optional(),
    font: XmlStringSchema.min(1).optional(),
    color: ColorSchema.optional(),
    /**  the text filled with a gradient (in place of `color`)  */
    gradient: GradientSchema.optional(),
    /**  text highlight (marker) color  */
    highlight: ColorSchema.optional(),
    /**  text language; a paragraph's applies to its runs  */
    lang: LangSchema.optional(),
    /**  character spacing in pt: positive expands, negative condenses
         (`spc`)  */
    charSpacing: z.number().min(-4000).max(4000).optional(),
    /**  capitals: `all` (ALL CAPS), `small` (Small Caps), `none` undoes
         capitals the text inherits (`cap`)  */
    caps: z.enum([ "all", "small", "none" ]).optional()
}

/**  superscript and subscript exclude each other  */
const oneBaseline = (f: { superscript?: boolean | undefined, subscript?: boolean | undefined }): boolean =>
    f.superscript !== true || f.subscript !== true

/**  a text colour and a text gradient exclude each other  */
const oneTextFill = (f: { color?: string | undefined, gradient?: unknown }): boolean =>
    f.color === undefined || f.gradient === undefined

/**  the issue of a text colour with a text gradient  */
const ONE_TEXT_FILL = { message: "text takes either 'color' or 'gradient' (not both)", path: [ "gradient" ] }

/**  One tab stop of a paragraph: its position from the left edge of the
     box in inches and how text aligns at it.  */
export const TabStopSchema = z.object({
    pos: z.number().min(0).max(50),
    align: z.enum([ "left", "center", "right", "decimal" ]).optional()
}).strict()

/**  One formatted text run inside a paragraph.  */
export const RunSchema = z.object({
    text: TextStringSchema,
    hyperlink: HyperlinkSchema.optional(),
    ...fontProps
}).strict().refine(oneBaseline, "a run is either 'superscript' or 'subscript' (not both)").refine(oneTextFill, ONE_TEXT_FILL)

/**  One paragraph of rich text: plain `text` or formatted `runs`.  */
export const ParagraphSchema = z.object({
    text: TextStringSchema.optional(),
    runs: z.array(RunSchema).optional(),
    level: z.number().int().min(0).max(8).optional(),
    alignment: z.enum(["left", "center", "right", "justify"]).optional(),
    /**  `true` a bullet (placeholders: their own bullet style), `"number"`
         a numbered list (1. 2. 3.), `false` none  */
    bullet: z.union([z.boolean(), z.literal("number")]).optional(),
    /**  space before / after the paragraph in pt  */
    spaceBefore: z.number().min(0).optional(),
    spaceAfter: z.number().min(0).optional(),
    /**  line spacing as a multiple of single spacing (1.5 = 150%)  */
    lineSpacing: z.number().positive().max(10).optional(),
    /**  indent of the paragraph's text from the left edge of the box in
         inches (PowerPoint's "Before text", `marL`)  */
    indent: z.number().min(0).max(50).optional(),
    /**  the first line's indent relative to `indent` in inches: positive
         a first-line indent, negative a hanging indent (`indent`)  */
    firstLine: z.number().min(-50).max(50).optional(),
    /**  tab stops: position from the left edge of the box in inches and
         alignment (default `left`); a tab character in the text jumps to
         the next one  */
    tabs: z.array(TabStopSchema).min(1).max(32).optional(),
    ...fontProps
}).strict().refine((p) => (p.text !== undefined) !== (p.runs !== undefined),
    "a paragraph needs either 'text' or 'runs' (not both)")
    .refine(oneBaseline, "a paragraph is either 'superscript' or 'subscript' (not both)").refine(oneTextFill, ONE_TEXT_FILL)

/**  Rich text content: a single plain string or a list of paragraphs.  */
export const RichTextSchema = z.union([TextStringSchema, z.array(ParagraphSchema).min(1)])

/**  Horizontal alignment of a table column or cell.  */
export const CellAlignSchema = z.enum(["left", "center", "right"])

/**  a transparency needs a solid fill to apply to (a gradient's stops
     carry their own)  */
const fillForTransparency = (e: { fill?: Fill | undefined, transparency?: number | undefined }): boolean =>
    e.transparency === undefined || typeof e.fill === "string"

/**  the issue of a transparency without a solid fill  */
const TRANSPARENCY_NEEDS_FILL = { message: "'transparency' needs a solid 'fill' (a gradient's stops take their own)",
    path: [ "transparency" ] }

/**  A styled table cell; `colspan`/`rowspan` merge it with its neighbours
     to the right / below, whose cells are then omitted from their rows
     (as in HTML).  */
export const TableCellSchema = z.object({
    text: RichTextSchema,
    bold: z.boolean().optional(),
    fill: ColorSchema.optional(),
    /**  transparency of `fill` in percent (0-100)  */
    transparency: TransparencySchema.optional(),
    color: ColorSchema.optional(),
    align: CellAlignSchema.optional(),
    valign: ValignSchema.optional(),
    colspan: z.number().int().min(1).optional(),
    rowspan: z.number().int().min(1).optional(),
    textDirection: TextDirectionSchema.optional()
}).strict().refine(fillForTransparency, TRANSPARENCY_NEEDS_FILL)

/**  One table cell: a plain value or a styled cell.  */
export const CellSchema = z.union([TextStringSchema, z.number(), z.boolean(), TableCellSchema])

/**  Table payload: headers, rows and optional styling.  */
export const TableSchema = z.object({
    headers: z.array(z.union([TextStringSchema, TableCellSchema])).optional(),
    rows: z.array(z.array(CellSchema)).min(1),
    style: z.object({
        headerBg: ColorSchema.optional(),
        headerFg: ColorSchema.optional(),
        altRowBg: ColorSchema.optional(),
        fontSize: z.number().positive().optional(),
        border: ColorSchema.optional(),
        /**  fixed header-row height in inches (uniform headers across tables)  */
        headerHeight: z.number().positive().optional(),
        /**  fixed body-row height in inches (uniform rows)  */
        rowHeight: z.number().positive().optional()
    }).strict().optional()
}).strict()

/**  A table style: a built-in PowerPoint style by name ("Medium Style 2 -
     Accent 1", "Light Style 1", "No Style, Table Grid") or GUID, or a
     style the deck defines (ppt/tableStyles.xml) by name or GUID --
     checked against the deck when planned  */
export const TableStyleSchema = XmlStringSchema.min(1).max(255)

/**  PowerPoint's Table Style Options of a table (`a:tblPr` attributes):
     the header row, a total row, the first and last column set apart and
     banded rows and columns, as its table style draws them  */
export const TableBandingSchema = z.object({
    firstRow: z.boolean().optional(),
    lastRow: z.boolean().optional(),
    firstCol: z.boolean().optional(),
    lastCol: z.boolean().optional(),
    bandRow: z.boolean().optional(),
    bandCol: z.boolean().optional()
}).strict().refine((b) => Object.values(b).some((v) => v !== undefined),
    "banding needs at least one of firstRow, lastRow, firstCol, lastCol, bandRow, bandCol")

/**  Chart types supported by the chart element (PptxGenJS naming).  */
export const ChartTypeSchema = z.enum([
    "bar", "barStacked", "column", "columnStacked", "line", "lineMarkers",
    "pie", "doughnut", "area", "areaStacked", "radar", "scatter", "bubble"
])

/**  The types a series of a combination chart takes (el.add and el.set
     `data` series `type`): columns, lines and areas share the category
     axis, so a column chart may show a series as a line and the reverse.  */
export const SeriesTypeSchema = z.enum([ "column", "columnStacked", "line", "area", "areaStacked" ])

/**  The chart types a combination starts from: their series may take
     another series type or the secondary value axis.  */
export const COMBINABLE = [ "column", "columnStacked", "line", "lineMarkers", "area", "areaStacked" ] as const

/**  The value axis a series is plotted against: the primary one (left,
     the default) or the secondary one (right, its own scale).  */
export const SeriesAxisSchema = z.enum([ "primary", "secondary" ])

/**  Where data labels sit; which positions a chart type allows is checked
     against the type (PowerPoint rejects the others).  */
export const LabelPositionSchema = z.enum([
    "center", "insideEnd", "insideBase", "outsideEnd", "bestFit", "left", "right", "above", "below"
])

/**  One chart axis: title, value range and number format.  */
const AxisSchema = z.object({
    title: XmlStringSchema.optional(),
    min: z.number().optional(),
    max: z.number().optional(),
    /**  number format code, e.g. "0%" or "#,##0"  */
    format: XmlStringSchema.min(1).optional()
}).strict()

/**  the data-label positions per chart type (bar/column stacked or not)  */
const LABEL_POSITIONS: Record<string, readonly string[]> = {
    clustered: [ "center", "insideEnd", "insideBase", "outsideEnd" ],
    stacked: [ "center", "insideEnd", "insideBase" ],
    line: [ "center", "left", "right", "above", "below" ],
    pie: [ "center", "insideEnd", "outsideEnd", "bestFit" ]
}

/**  the label-position family of a chart, null when it takes none  */
const labelFamily = (type: string, stacked: boolean): string | null => {
    if (["bar", "column"].includes(type))
        return stacked ? "stacked" : "clustered"
    if (["barStacked", "columnStacked"].includes(type))
        return "stacked"
    if (["line", "lineMarkers", "scatter", "bubble"].includes(type))
        return "line"
    return type === "pie" ? "pie" : null
}

/**  the series type a chart type plots its own series as  */
export const seriesTypeOf = (type: string): string => type === "lineMarkers" ? "line" : type

/**  Chart payload: type, categories and one or more data series; a
     series of a column, line or area chart may take another series type
     (`type`) and the secondary value axis (`axis`) -- a combination
     chart.  */
export const ChartSchema = z.object({
    type: ChartTypeSchema,
    categories: z.array(z.union([XmlStringSchema, z.number()])).optional(),
    series: z.array(z.object({
        name: XmlStringSchema,
        values: z.array(z.number()).optional(),
        x: z.array(z.number()).optional(),
        y: z.array(z.number()).optional(),
        size: z.array(z.number()).optional(),
        /**  the series as columns, a line or an area (default: the
             chart's type)  */
        type: SeriesTypeSchema.optional(),
        /**  the value axis it is plotted against (default `primary`)  */
        axis: SeriesAxisSchema.optional()
    }).strict()).min(1),
    title: XmlStringSchema.optional(),
    colors: z.array(ColorSchema).optional(),
    /**  show the legend (`true`: at the bottom) or place it  */
    legend: z.union([z.boolean(), z.enum(["top", "bottom", "left", "right"])]).optional(),
    fontSize: z.number().positive().optional(),
    /**  data labels: values (default when `labels` is given) and/or
         percentages (pie/doughnut), number format, position  */
    labels: z.object({
        value: z.boolean().optional(),
        percent: z.boolean().optional(),
        format: XmlStringSchema.min(1).optional(),
        position: LabelPositionSchema.optional()
    }).strict().optional(),
    /**  x = category axis (the x value axis of scatter/bubble), y = value
         axis, y2 = the secondary value axis of a combination chart  */
    axes: z.object({ x: AxisSchema.optional(), y: AxisSchema.optional(), y2: AxisSchema.optional() }).strict().optional(),
    /**  bar/column/area: stack the series to 100%  */
    stacked: z.literal("percent").optional(),
    /**  line: smoothed lines  */
    smooth: z.boolean().optional(),
    /**  doughnut: hole size in percent of the diameter  */
    holeSize: z.number().int().min(10).max(90).optional()
}).strict().superRefine((c, ctx) => {
    const issue = (path: (string | number)[], message: string): void => {
        ctx.addIssue({ code: "custom", path, message })
    }
    const xy = c.type === "scatter" || c.type === "bubble"
    if (c.axes !== undefined && (c.type === "pie" || c.type === "doughnut"))
        issue([ "axes" ], `a ${c.type} chart has no axes`)
    const x = c.axes?.x
    if (x !== undefined && !xy && (x.min !== undefined || x.max !== undefined || x.format !== undefined))
        issue([ "axes", "x" ], "only the x axis of a scatter or bubble chart takes min, max and format")
    for (const [ key, axis ] of Object.entries(c.axes ?? {}))
        if (axis?.min !== undefined && axis.max !== undefined && axis.min >= axis.max)
            issue([ "axes", key ], "'min' must be below 'max'")
    if (c.labels?.percent === true && c.type !== "pie" && c.type !== "doughnut")
        issue([ "labels", "percent" ], "percent labels need a pie or doughnut chart")
    /*  a combination: series of another type or on the secondary axis  */
    const combined = c.series.some((s) => (s.type !== undefined && s.type !== seriesTypeOf(c.type)) || s.axis === "secondary")
    c.series.forEach((s, i) => {
        for (const field of [ "type", "axis" ] as const)
            if (s[field] !== undefined && !(COMBINABLE as readonly string[]).includes(c.type))
                issue([ "series", i, field ], `a series '${field}' needs a ${COMBINABLE.join(", ")} chart (a ${c.type} chart `
                    + "combines with no other type)")
    })
    if (c.series.every((s) => s.axis === "secondary"))
        issue([ "series" ], "at least one series stays on the primary axis")
    if (c.axes?.y2 !== undefined && !c.series.some((s) => s.axis === "secondary"))
        issue([ "axes", "y2" ], "a secondary axis (y2) needs a series with axis 'secondary'")
    const position = c.labels?.position
    const kinds = [ ...new Set([ c.type, ...c.series.flatMap((s) => s.type === undefined ? [] : [ s.type ]) ]) ]
    for (const kind of position === undefined ? [] : kinds) {
        const family = labelFamily(kind, c.stacked !== undefined)
        const allowed = family === null ? [] : LABEL_POSITIONS[family] ?? []
        if (!allowed.includes(position as string)) {
            issue([ "labels", "position" ], allowed.length === 0
                ? `a ${kind} ${kind === c.type ? "chart" : "series"} takes no label position`
                : `a ${c.stacked !== undefined ? "percent-stacked " : ""}${kind} ${kind === c.type ? "chart" : "series"} takes the `
                    + `label positions ${allowed.join(", ")}`)
            break
        }
    }
    if (c.stacked !== undefined && !["bar", "barStacked", "column", "columnStacked", "area", "areaStacked"].includes(c.type))
        issue([ "stacked" ], "percent stacking needs a bar, column or area chart")
    else if (c.stacked !== undefined && combined)
        issue([ "stacked" ], "percent stacking needs one series type on one axis -- not a combination")
    if (c.smooth !== undefined && !["line", "lineMarkers"].includes(c.type) && !c.series.some((s) => s.type === "line"))
        issue([ "smooth" ], "smoothing needs a line chart (or a line series)")
    /*  scatter and bubble series share one x column (PptxGenJS)  */
    if (xy)
        c.series.forEach((s, i) => {
            if (s.x === undefined || s.y === undefined || s.x.length !== s.y.length)
                issue([ "series", i ], `a ${c.type} series needs 'x' and 'y' of the same length`)
            else if (JSON.stringify(s.x) !== JSON.stringify(c.series[0]?.x))
                issue([ "series", i, "x" ], `all series of a ${c.type} chart share the same 'x' values`)
            if (c.type === "bubble" && s.size?.length !== s.x?.length)
                issue([ "series", i, "size" ], "a bubble series needs one 'size' per point")
        })
    if (c.holeSize !== undefined && c.type !== "doughnut")
        issue([ "holeSize" ], "a hole size needs a doughnut chart")
})

/**  New data of an existing or planned chart (el.set `data`), in el.add's
     vocabulary: `categories` and series `values` for a category chart,
     series `x`, `y` (and bubble `size`) for a scatter or bubble chart.
     Without `categories` a category chart keeps its own. A `null` value
     is an empty point (a gap): the chart caches no point there, its
     workbook cell is empty.  */
export const ChartDataPatchSchema = z.object({
    categories: z.array(z.union([XmlStringSchema, z.number()])).min(1).optional(),
    series: z.array(z.object({
        name: XmlStringSchema,
        values: z.array(z.number().nullable()).min(1).optional(),
        x: z.array(z.number().nullable()).min(1).optional(),
        y: z.array(z.number().nullable()).min(1).optional(),
        size: z.array(z.number().nullable()).min(1).optional(),
        /**  the series as columns, a line or an area; default: as it
             is (a new series: as the one before it)  */
        type: SeriesTypeSchema.optional(),
        /**  the value axis it is plotted against; default: as it is  */
        axis: SeriesAxisSchema.optional()
    }).strict()).min(1)
}).strict().superRefine((d, ctx) => {
    const issue = (path: (string | number)[], message: string): void => {
        ctx.addIssue({ code: "custom", path, message })
    }
    const xy = d.series.some((s) => s.x !== undefined || s.y !== undefined || s.size !== undefined)
    if (xy && d.categories !== undefined)
        issue([ "categories" ], "scatter and bubble data take no 'categories' -- give each series 'x' and 'y'")
    d.series.forEach((s, i) => {
        if (!xy && s.values === undefined)
            issue([ "series", i ], "a series gives 'values' (category chart) or 'x' and 'y' (scatter, bubble)")
        else if (xy && s.values !== undefined)
            issue([ "series", i, "values" ], "a series gives either 'values' or 'x' and 'y', not both")
        else if (xy && (s.type !== undefined || s.axis !== undefined))
            issue([ "series", i ], "a scatter or bubble series takes no 'type' or 'axis'")
        else if (xy && (s.x === undefined || s.y === undefined || s.x.length !== s.y.length))
            issue([ "series", i ], "a scatter or bubble series needs 'x' and 'y' of the same length")
        else if (xy && JSON.stringify(s.x) !== JSON.stringify(d.series[0]?.x))
            issue([ "series", i, "x" ], "all series share the same 'x' values")
        else if (xy && s.size !== undefined && s.size.length !== s.x?.length)
            issue([ "series", i, "size" ], "a bubble series needs one 'size' per point")
        else if (!xy && s.values !== undefined) {
            const count = d.categories?.length ?? d.series[0]?.values?.length
            if (s.values.length !== count)
                issue([ "series", i, "values" ], d.categories !== undefined
                    ? `${s.values.length} value(s) for ${d.categories.length} categor${d.categories.length === 1 ? "y" : "ies"}`
                    : `${s.values.length} value(s), the first series has ${count ?? 0}`)
        }
    })
    if (xy && d.series.some((s) => s.size !== undefined) && d.series.some((s) => s.size === undefined))
        issue([ "series" ], "give 'size' for every series of a bubble chart or for none")
})

/**  Shape types supported by the shape element: a curated set of the
     preset geometries (`a:prstGeom`), named as PowerPoint and PptxGenJS
     name them.  */
export const ShapeTypeSchema = z.enum([
    /*  basic shapes  */
    "rect", "roundRect", "round1Rect", "round2SameRect", "snip1Rect", "ellipse", "diamond", "triangle",
    "parallelogram", "trapezoid", "pentagon", "hexagon", "octagon", "plus", "donut", "pie", "blockArc",
    "can", "frame", "star5", "cloud", "heart", "line",
    /*  arrows and process steps  */
    "rightArrow", "leftArrow", "upArrow", "downArrow", "leftRightArrow", "upDownArrow",
    "notchedRightArrow", "curvedRightArrow", "circularArrow", "homePlate", "chevron",
    /*  callouts, brackets and braces  */
    "wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout",
    "leftBracket", "rightBracket", "leftBrace", "rightBrace",
    /*  flowchart  */
    "flowChartProcess", "flowChartDecision", "flowChartTerminator", "flowChartDocument",
    "flowChartPredefinedProcess", "flowChartConnector"
])

/**  Line end decoration of a connector.  */
export const ArrowSchema = z.enum(["none", "arrow", "triangle", "stealth", "diamond", "oval"])

/**  Dash style of an outline (a connector, a shape's or textbox's border):
     PowerPoint's preset dashes, `long*` written as OOXML's `lg*`.  */
export const DashSchema = z.enum([ "solid", "dash", "dot", "dashDot", "longDash", "longDashDot", "longDashDotDot",
    "sysDash", "sysDot", "sysDashDot", "sysDashDotDot" ])

/**  The address of an element on a slide: a top-level element by its
     name (exactly, or as the prefix of a generated `<name>-<uuid>`), or a
     child of a group by its path of names from the top-level group down
     (`["Group", "Child"]`, nested groups allowed).  */
export const ElementAddressSchema = z.union([ z.string().min(1), z.array(z.string().min(1)).min(1) ])

/**  The side of an element a glued connector end attaches to: its top,
     right, bottom or left connection site, or `auto` -- the side facing
     the other end.  */
export const ConnectorSideSchema = z.enum([ "top", "right", "bottom", "left", "auto" ])

/**  One end of a connector: a point `[x, y]` in inches, or glued to an
     element (`{el, side}`): the connector starts or ends at that
     element's connection site and follows it when it moves.  */
export const ConnectorEndSchema = z.union([
    z.tuple([z.number(), z.number()]),
    z.object({
        el: ElementAddressSchema,
        side: ConnectorSideSchema.optional()
    }).strict()
])

/**  The path of a connector: `straight` (a straight line), `elbow`
     (horizontal and vertical segments) or `curved`.  */
export const ConnectorRouteSchema = z.enum([ "straight", "elbow", "curved" ])

/**  a dash on a new element needs an outline to apply to  */
const borderForDash = (e: { border?: Fill | undefined, dash?: string | undefined, shape?: string | undefined }): boolean =>
    e.dash === undefined || e.border !== undefined || e.shape === "line"

/**  the issue of a dash without a border  */
const DASH_NEEDS_BORDER = { message: "'dash' needs a 'border'", path: [ "dash" ] }

/**  Text box layout shared by textbox and shape: anchoring, inner margin
     and text direction.  */
const boxTextProps = {
    valign: ValignSchema.optional(),
    margin: MarginSchema.optional(),
    textDirection: TextDirectionSchema.optional(),
    /**  text columns of the box (1-16, `numCol`) and the gap between
         them in inches (`spcCol`)  */
    columns: TextColumnsSchema.optional(),
    columnGap: ColumnGapSchema.optional()
}

/**  Accessibility description of an element: `altText` (screen readers,
     `cNvPr@descr`) and `title` (`cNvPr@title`).  */
const describedProps = {
    altText: XmlStringSchema.optional(),
    title: XmlStringSchema.optional()
}

/**  Stacking order of an element among the slide's elements: `front`
     (the default of el.add) and `back` move it to the top or bottom,
     `forward` and `backward` one element up or down.  */
export const ZOrderSchema = z.enum([ "front", "back", "forward", "backward" ])

/**  Depth effects of a textbox, shape or picture: a shadow and a glow.  */
const effectProps = {
    shadow: ShadowSchema.optional(),
    glow: GlowSchema.optional()
}

/**  The stacking order of a new element: placed in front, then moved.  */
const orderedProps = {
    zOrder: ZOrderSchema.optional()
}

/**  A free element placed by `el.add`, discriminated by `type`.  */
export const ElementSchema = z.discriminatedUnion("type", [
    z.object({
        type: z.literal("textbox"),
        frame: FrameSchema,
        text: RichTextSchema,
        /**  a solid colour or a gradient  */
        fill: FillSchema.optional(),
        /**  transparency of a solid `fill` in percent (0-100)  */
        transparency: TransparencySchema.optional(),
        /**  outline: a solid colour or a gradient  */
        border: FillSchema.optional(),
        borderPt: z.number().positive().optional(),
        /**  dash style of the border  */
        dash: DashSchema.optional(),
        ...effectProps,
        /**  design style: `card`, `glass` or `plain`  */
        style: z.enum([ "card", "glass", "plain" ]).optional(),
        ...boxTextProps,
        /**  text language of the element (paragraphs and runs may override)  */
        lang: LangSchema.optional(),
        /**  click target of the whole box (URL or slide link)  */
        hyperlink: HyperlinkSchema.optional(),
        ...describedProps,
        ...orderedProps,
        name: XmlStringSchema.optional()
    }).strict().refine(fillForTransparency, TRANSPARENCY_NEEDS_FILL).refine(borderForDash, DASH_NEEDS_BORDER),
    z.object({
        type: z.literal("table"),
        frame: FrameSchema,
        data: TableSchema,
        /**  column widths in inches (as `state` reports them); scaled to
             `frame.w` when that is given  */
        colWidths: z.array(z.number().positive()).min(1).optional(),
        /**  horizontal alignment per column (a cell's own `align` wins)  */
        colAlign: z.array(CellAlignSchema).min(1).optional(),
        /**  text direction of every cell (a cell's own wins)  */
        textDirection: TextDirectionSchema.optional(),
        /**  text language of every cell  */
        lang: LangSchema.optional(),
        /**  table style (built-in name or GUID, or the deck's): the style
             draws header, banding, borders and fills -- only the fills,
             colours and borders the payload gives are written  */
        style: TableStyleSchema.optional(),
        /**  the table style options; unless given, the header row follows
             `headers` and -- with a `style` -- the rows are banded  */
        banding: TableBandingSchema.optional(),
        ...describedProps,
        ...orderedProps,
        name: XmlStringSchema.optional()
    }).strict(),
    z.object({
        type: z.literal("chart"),
        frame: FrameSchema,
        data: ChartSchema,
        ...describedProps,
        ...orderedProps,
        name: XmlStringSchema.optional()
    }).strict(),
    z.object({
        type: z.literal("shape"),
        frame: FrameSchema,
        shape: ShapeTypeSchema,
        text: RichTextSchema.optional(),
        /**  a solid colour or a gradient  */
        fill: FillSchema.optional(),
        /**  transparency of a solid `fill` in percent (0-100)  */
        transparency: TransparencySchema.optional(),
        /**  outline (of a `line`: its stroke): a solid colour or a gradient  */
        border: FillSchema.optional(),
        borderPt: z.number().positive().optional(),
        /**  dash style of the border (of a `line`: its stroke)  */
        dash: DashSchema.optional(),
        ...effectProps,
        /**  corner radius of a rounded shape (roundRect, round1Rect,
             round2SameRect, snip1Rect): inches or `full`  */
        radius: RadiusSchema.optional(),
        /**  design style: `card`, `pill` (a rounded shape), `glass`,
             `heading-rule` (a `line`) or `plain`  */
        style: DesignStyleSchema.optional(),
        fontColor: ColorSchema.optional(),
        fontSize: z.number().positive().optional(),
        ...boxTextProps,
        /**  text language of the shape's text  */
        lang: LangSchema.optional(),
        /**  click target of the whole shape (URL or slide link), e.g. a
             back button  */
        hyperlink: HyperlinkSchema.optional(),
        ...describedProps,
        ...orderedProps,
        name: XmlStringSchema.optional()
    }).strict().refine(fillForTransparency, TRANSPARENCY_NEEDS_FILL).refine(borderForDash, DASH_NEEDS_BORDER)
        .refine((e) => e.radius === undefined || (ROUNDED_SHAPES as readonly string[]).includes(e.shape),
            { message: `'radius' needs a rounded shape (${ROUNDED_SHAPES.join(", ")})`, path: [ "radius" ] })
        .refine((e) => e.style !== "pill" || (ROUNDED_SHAPES as readonly string[]).includes(e.shape),
            { message: `style 'pill' needs a rounded shape (${ROUNDED_SHAPES.join(", ")})`, path: [ "style" ] })
        .refine((e) => (e.style === "heading-rule") === (e.shape === "line") || e.style === undefined || e.style === "plain",
            { message: "style 'heading-rule' is for a 'line' (or a connector); a line takes 'heading-rule' or 'plain'",
                path: [ "style" ] }),
    z.object({
        type: z.literal("image"),
        frame: FrameSchema,
        path: z.string().min(1),
        /**  how the image takes the frame: `stretch` (default) distorts it,
             `crop` covers the frame and cuts the overhang off centered,
             `contain` keeps the frame and fits the whole image inside it,
             centered (the rest of the frame stays empty)  */
        fit: z.enum(["crop", "contain", "stretch"]).optional(),
        /**  `fit: "crop"`: which part of the image stays visible  */
        focus: FocusSchema.optional(),
        /**  click target of the picture (URL or slide link)  */
        hyperlink: HyperlinkSchema.optional(),
        ...effectProps,
        ...describedProps,
        ...orderedProps,
        name: XmlStringSchema.optional()
    }).strict().refine((e) => e.focus === undefined || e.fit === "crop", { message: "'focus' needs 'fit: \"crop\"'", path: [ "focus" ] }),
    z.object({
        type: z.literal("connector"),
        /**  the start and the end: a point `[x, y]` in inches, or glued
             to an element (`{el, side}`)  */
        from: ConnectorEndSchema,
        to: ConnectorEndSchema,
        /**  the path between the ends (default `straight`)  */
        route: ConnectorRouteSchema.optional(),
        /**  a solid colour or a gradient along the line  */
        color: FillSchema.optional(),
        widthPt: z.number().positive().optional(),
        dash: DashSchema.optional(),
        /**  decoration at the `from` / `to` end  */
        startArrow: ArrowSchema.optional(),
        endArrow: ArrowSchema.optional(),
        /**  design style: `heading-rule` or `plain`  */
        style: z.enum([ "heading-rule", "plain" ]).optional(),
        ...describedProps,
        ...orderedProps,
        name: XmlStringSchema.optional()
    }).strict()
])

/**  The target of an animation step: an element by its address, or a part
     of it -- paragraphs of its text (`paragraph`: a 0-based index, a range
     `[first, last]`, or `"each"`: one effect per paragraph, the first at
     the step's start, the others on click), or one series or category of
     a chart.  */
export const AnimTargetSchema = z.union([
    ElementAddressSchema,
    z.object({
        el: ElementAddressSchema,
        paragraph: z.union([ z.number().int().min(0), z.tuple([ z.number().int().min(0), z.number().int().min(0) ])
            .refine(([ a, b ]) => a <= b, "a paragraph range [first, last] needs first <= last"), z.literal("each") ])
    }).strict(),
    z.object({ el: ElementAddressSchema, series: z.number().int().min(0) }).strict(),
    z.object({ el: ElementAddressSchema, category: z.number().int().min(0) }).strict()
])

/**  the classes of animation effects  */
export const AnimTypeSchema = z.enum([ "entrance", "emphasis", "exit", "path" ])

/**  How a motion path moves: `smooth` (PowerPoint's smooth start and
     smooth end, half the time each) or `linear` (one speed).  */
export const EaseSchema = z.enum([ "smooth", "linear" ])

/**  One effect of a slide's animation sequence (an Animation Pane entry).
     `effect` and `dir` come from the effect catalogue (`pptc help anim`,
     the skill's references/animations.md); times in seconds.  */
export const AnimStepSchema = z.object({
    /**  the element (or part of it) the effect animates  */
    target: AnimTargetSchema,
    type: AnimTypeSchema,
    /**  the effect's name, e.g. `fade`, `fly`, `wipe`, `growShrink`  */
    effect: z.string().min(1),
    /**  the option of an effect that has some (the side it comes from or
         goes to, `in`/`out`, ...); default: PowerPoint's  */
    dir: z.string().min(1).optional(),
    /**  `click` (default) starts a new click, `with` plays with the
         previous effect, `after` after it  */
    start: z.enum([ "click", "with", "after" ]).optional(),
    /**  duration in seconds (default: the effect's own)  */
    duration: z.number().positive().max(3600).optional(),
    /**  delay after the start in seconds  */
    delay: z.number().min(0).max(3600).optional(),
    /**  how often it plays (e.g. 2, 2.5), or `indefinite` (until the
         slide ends)  */
    repeat: z.union([ z.number().positive().max(1000), z.literal("indefinite") ]).optional(),
    /**  return to the state before the effect when done  */
    rewind: z.boolean().optional(),
    /**  play forward, then backward  */
    autoReverse: z.boolean().optional(),
    /**  the target colour of a colour effect (changeFillColor,
         changeLineColor, changeFontColor, ...)  */
    color: ColorSchema.optional(),
    /**  the amount of growShrink (size in percent, e.g. 150), spin
         (degrees, e.g. 360) or transparency (percent, 0-100; 0 makes a
         transparent element opaque again)  */
    amount: z.number().min(0).max(100000).optional(),
    /**  a motion path of its own (type `path`): PowerPoint's path syntax
         relative to the slide size, from the element's position --
         `M 0 0 L 0.25 0 E` moves a quarter slide width to the right  */
    path: z.string().regex(/^M(\s+-?\d*\.?\d+(e-?\d+)?){2}(\s+([MLC](\s+-?\d*\.?\d+(e-?\d+)?){2,6}|Z))*\s+E$/i,
        "expected a path like 'M 0 0 L 0.25 0 E' (M, L, C with x y pairs relative to the slide size, Z, ending in E)").optional(),
    /**  how a motion path (type `path`) moves: `smooth` -- PowerPoint's
         smooth start and end (half the time each, the catalogue's own)
         -- or `linear` at one speed; default: the effect's own  */
    ease: EaseSchema.optional()
}).strict()

/**  The sequence an animation op works on: the main sequence (default),
     or the interactive sequence an element starts when clicked
     (`{click: "Button"}`, a trigger).  */
export const AnimSequenceSchema = z.union([ z.literal("main"), z.object({ click: ElementAddressSchema }).strict() ])

/**  What an explainer step shows or hides: an element by its address,
     or paragraphs of its text (a 0-based index or a range
     `[first, last]`) -- the visible explanation built up step by step;
     an item may take an effect of its own (`effect`, `dir`, `duration`:
     e.g. a load bar wiping in from the left) in place of the defaults.  */
export const ExplainTargetSchema = z.union([
    ElementAddressSchema,
    z.object({
        el: ElementAddressSchema,
        paragraph: z.union([ z.number().int().min(0), z.tuple([ z.number().int().min(0), z.number().int().min(0) ])
            .refine(([ a, b ]) => a <= b, "a paragraph range [first, last] needs first <= last") ]).optional(),
        /**  the entrance (show) or exit (hide) effect of this item, from
             the catalogue (`pptc help anim`)  */
        effect: z.string().min(1).optional(),
        dir: z.string().min(1).optional(),
        duration: z.number().positive().max(3600).optional()
    }).strict()
])

/**  An element an explainer step highlights: `color` (default) gives
     its fill a colour (default `accent2`) held until the next step,
     `pulse` makes it pulse once.  */
export const ExplainHighlightSchema = z.object({
    el: ElementAddressSchema,
    style: z.enum([ "color", "pulse" ]).optional(),
    color: ColorSchema.optional()
}).strict().refine((h) => h.color === undefined || h.style !== "pulse", "a 'pulse' highlight takes no 'color'")

/**  An element an explainer step moves: by an offset (`to: {dx, dy}`,
     inches) or to a place (`to: {x, y}`, its top-left corner in inches;
     an axis left out stays) -- from where its moves of the earlier steps
     left it; or along a straight, elbow or curved connector (`along`,
     from its start to its end, `reverse` from its end to its start).
     `ease`: `smooth` (default: smooth start and end) or `linear`.  */
export const ExplainMoveSchema = z.union([
    z.object({
        el: ElementAddressSchema,
        to: z.union([
            z.object({ dx: z.number().min(-1000).max(1000).optional(), dy: z.number().min(-1000).max(1000).optional() }).strict()
                .refine((t) => t.dx !== undefined || t.dy !== undefined, "an offset needs 'dx' or 'dy'"),
            z.object({ x: z.number().min(-1000).max(1000).optional(), y: z.number().min(-1000).max(1000).optional() }).strict()
                .refine((t) => t.x !== undefined || t.y !== undefined, "a place needs 'x' or 'y'")
        ]),
        ease: EaseSchema.optional()
    }).strict(),
    z.object({
        el: ElementAddressSchema,
        along: ElementAddressSchema,
        reverse: z.boolean().optional(),
        ease: EaseSchema.optional()
    }).strict()
])

/**  A packet an explainer step sends along a connector (straight, elbow
     or curved): a labelled element (a pill with its text, a dot and its
     label grouped) whose place on the slide is its static picture -- a
     label beside its hop. In the step it appears at the connector's
     start (`reverse`: its end), travels along it, leaves at the other
     end, and the arrival plays there: `ripple` (default) a ring at the
     element the end is glued to (at the end point when it is glued to
     nothing), `pulse` that element pulses, `none`. `ease` as a move's.  */
export const ExplainSendSchema = z.object({
    el: ElementAddressSchema,
    along: ElementAddressSchema,
    reverse: z.boolean().optional(),
    arrive: z.enum([ "ripple", "pulse", "none" ]).optional(),
    ease: EaseSchema.optional()
}).strict()

/**  the actions of an explainer step that animate something  */
const EXPLAIN_ACTIONS = [ "show", "hide", "highlight", "move", "send", "dim", "undim" ] as const

/**  One step of an explainer animation: one click (or, with `wait`, an
     automatic advance after that many seconds), everything in it at
     once -- elements (or paragraphs) entering and leaving, highlights,
     moves, packets sent along connectors, elements dimmed and undimmed
     -- and what the speaker says (`say`: a paragraph of the speaker
     notes, `[n] ...`). The highlights of a step with a send play when
     the packet arrives.  */
export const ExplainStepSchema = z.object({
    show: z.array(ExplainTargetSchema).min(1).optional(),
    hide: z.array(ExplainTargetSchema).min(1).optional(),
    highlight: z.union([ ExplainHighlightSchema, z.array(ExplainHighlightSchema).min(1) ]).optional(),
    move: z.union([ ExplainMoveSchema, z.array(ExplainMoveSchema).min(1) ]).optional(),
    send: z.union([ ExplainSendSchema, z.array(ExplainSendSchema).min(1) ]).optional(),
    /**  elements made transparent (default 60 %) until an `undim`  */
    dim: z.array(ElementAddressSchema).min(1).optional(),
    /**  dimmed elements made opaque again  */
    undim: z.array(ElementAddressSchema).min(1).optional(),
    say: XmlStringSchema.min(1).refine((s) => !/[\r\n]/.test(s), "'say' is one paragraph of the speaker notes -- no line break")
        .optional(),
    /**  play this step that many seconds after the previous one ends
         instead of on a click  */
    wait: z.number().min(0).max(3600).optional()
}).strict().refine((s) => EXPLAIN_ACTIONS.some((a) => s[a] !== undefined),
    `an explainer step needs at least one of ${EXPLAIN_ACTIONS.join(", ")} ('say' and 'wait' alone animate nothing)`)

/**  the effect of an explainer's show or hide actions  */
const ExplainEffectSchema = z.object({
    effect: z.string().min(1).optional(),
    dir: z.string().min(1).optional(),
    duration: z.number().positive().max(3600).optional()
}).strict()

/**  The effects of an explainer's actions where the defaults do not
     fit: `show` an entrance effect (default `fade`, 0.5 s), `hide` an
     exit effect (default `fade`, 0.5 s), `highlight` the colour
     (default `accent2`) and duration, `move` the duration (default 1 s,
     also a send's travel) and `ease` (default `smooth`), `dim` the
     transparency in percent (default 60), `send` the packet's entrance
     (`show`, default `zoom` in, 0.25 s) and exit (`hide`, default `zoom`
     out, 0.25 s) and the arrival ring's colour (`ripple.color`, default
     `accent2`).  */
export const ExplainDefaultsSchema = z.object({
    show: ExplainEffectSchema.optional(),
    hide: ExplainEffectSchema.optional(),
    highlight: z.object({ color: ColorSchema.optional(), duration: z.number().positive().max(3600).optional() }).strict().optional(),
    move: z.object({ duration: z.number().positive().max(3600).optional(), ease: EaseSchema.optional() }).strict().optional(),
    dim: z.object({ amount: z.number().positive().max(100).optional() }).strict().optional(),
    send: z.object({
        show: ExplainEffectSchema.optional(),
        hide: ExplainEffectSchema.optional(),
        ripple: z.object({ color: ColorSchema.optional() }).strict().optional()
    }).strict().optional()
}).strict()

/**  How the slide show leaves a slide: on a click (default true) and/or
     after a time in seconds.  */
export const TransitionAdvanceSchema = z.object({
    click: z.boolean().optional(),
    after: z.number().min(0).max(86399).optional()
}).strict()

/**  A slide's transition (how it enters in the slide show): `type` and
     `dir` from the transition catalogue (`pptc help transitions`, the
     skill's references/transitions.md), `by` for Morph; `"none"` removes
     the transition (no effect, advance on click).  */
export const TransitionSchema = z.union([ z.literal("none"), z.object({
    /**  the transition, e.g. `fade`, `push`, `wipe`, `morph`; `none`: no
         effect (an advance of its own only)  */
    type: z.string().min(1),
    /**  the option of a transition that has some -- PowerPoint's Effect
         Option: `left`, `top`, `horizontalIn`, `throughBlack`, ...;
         default: PowerPoint's  */
    dir: z.string().min(1).optional(),
    /**  Morph only: what morphs -- whole objects (default), words or
         characters of matching text  */
    by: z.enum([ "object", "word", "char" ]).optional(),
    /**  duration in seconds (default: the transition's own)  */
    duration: z.number().positive().max(59.99).optional(),
    /**  how the slide show leaves the slide  */
    advance: TransitionAdvanceSchema.optional()
}).strict() ])

/**  A slide's own background (slide.add / slide.fill `background`): a
     solid `color`; a picture (`image`, `fit`: `crop` -- the default --
     covers the slide and cuts the overhang off at the `focus`, `stretch`
     distorts it to the slide, `tile` repeats it at its own size); a
     `gradient` (`stops` of two to ten colours, `type` linear -- the
     default -- at an `angle` in degrees, 90: top to bottom, or radial
     from the centre); `"layout"`: the slide's own background goes, the
     layout's shows again.  */
export const BackgroundSchema = z.union([
    z.object({ color: ColorSchema }).strict(),
    z.object({
        image: z.string().min(1),
        fit: z.enum([ "crop", "stretch", "tile" ]).optional(),
        focus: FocusSchema.optional()
    }).strict().refine((b) => b.focus === undefined || (b.fit ?? "crop") === "crop", { message: "'focus' needs 'fit: \"crop\"'",
        path: [ "focus" ] })
        .refine((b) => !/\.svg$/i.test(b.image), { message: "a background picture is a bitmap (PNG, JPEG, GIF, BMP, WebP) -- not an SVG",
            path: [ "image" ] }),
    z.object({ gradient: GradientSchema }).strict(),
    z.literal("layout")
])

/**  The date formats of a date field (`a:fld type`), as PowerPoint's
     Date and Time dialog lists them; how a format shows depends on the
     field's language (en-US: `datetime1` 12/1/2026, `datetime2`
     Tuesday, December 1, 2026, `datetime3` 1 December 2026, `datetime4`
     December 1, 2026, `datetime5` 1-Dec-26, `datetime6` December 26,
     `datetime7` Dec-26, `datetime8` 12/1/2026 1:30 PM, `datetime9`
     12/1/2026 1:30:45 PM, `datetime10` 13:30, `datetime11` 13:30:45,
     `datetime12` 1:30 PM, `datetime13` 1:30:45 PM); `datetime` is the
     language's default.  */
export const DATE_FORMATS = [ "datetime", "datetime1", "datetime2", "datetime3", "datetime4", "datetime5", "datetime6", "datetime7",
    "datetime8", "datetime9", "datetime10", "datetime11", "datetime12", "datetime13" ] as const

/**  A date field's format (`DATE_FORMATS`).  */
export const DateFormatSchema = z.enum(DATE_FORMATS)

/**  The date of a slide's date placeholder (slide.add / slide.fill
     `date`): `true` the layout's date field (updating, in the layout's
     format), `false` none, `{format}` an updating date in that format,
     `{fixed}` a date that never changes (the text as given).  */
export const DateFieldSchema = z.union([ z.boolean(), z.object({ format: DateFormatSchema }).strict(),
    z.object({ fixed: XmlStringSchema.min(1).refine((s) => !/[\r\n\v]/.test(s), "a fixed date is one line") }).strict() ])

/**  Inferred payload types (single source of truth: the schemas above).  */
export type RichText = z.infer<typeof RichTextSchema>
export type Paragraph = z.infer<typeof ParagraphSchema>
export type Run = z.infer<typeof RunSchema>
export type TabStop = z.infer<typeof TabStopSchema>
export type TableData = z.infer<typeof TableSchema>
export type TableCell = z.infer<typeof TableCellSchema>
export type TableBanding = z.infer<typeof TableBandingSchema>
export type TextDirection = z.infer<typeof TextDirectionSchema>
export type ChartData = z.infer<typeof ChartSchema>
export type ChartDataPatch = z.infer<typeof ChartDataPatchSchema>
export type SeriesType = z.infer<typeof SeriesTypeSchema>
export type SeriesAxis = z.infer<typeof SeriesAxisSchema>
export type ElementSpec = z.infer<typeof ElementSchema>
export type ZOrder = z.infer<typeof ZOrderSchema>
export type Dash = z.infer<typeof DashSchema>
export type ElementAddress = z.infer<typeof ElementAddressSchema>
export type ConnectorEnd = z.infer<typeof ConnectorEndSchema>
export type ConnectorSide = z.infer<typeof ConnectorSideSchema>
export type ConnectorRoute = z.infer<typeof ConnectorRouteSchema>
export type AnimTarget = z.infer<typeof AnimTargetSchema>
export type AnimType = z.infer<typeof AnimTypeSchema>
export type AnimStep = z.infer<typeof AnimStepSchema>
export type AnimSequence = z.infer<typeof AnimSequenceSchema>
export type ExplainTarget = z.infer<typeof ExplainTargetSchema>
export type ExplainHighlight = z.infer<typeof ExplainHighlightSchema>
export type ExplainMove = z.infer<typeof ExplainMoveSchema>
export type ExplainSend = z.infer<typeof ExplainSendSchema>
export type Ease = z.infer<typeof EaseSchema>
export type ExplainStep = z.infer<typeof ExplainStepSchema>
export type ExplainDefaults = z.infer<typeof ExplainDefaultsSchema>
export type Transition = z.infer<typeof TransitionSchema>
export type DateField = z.infer<typeof DateFieldSchema>
export type Focus = z.infer<typeof FocusSchema>
export type Background = z.infer<typeof BackgroundSchema>
