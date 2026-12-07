/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/elements: translate validated ElementSpec payloads into PptxGenJS
**  calls on a generator slide; engine/inplace/transplant moves the result
**  into the target slide. What PptxGenJS cannot write is finished on its
**  output here: theme colors (written as color tokens first), one
**  paragraph property set per paragraph, picture crops, the number
**  format of a scatter chart's x axis, an area chart's grouping and a
**  table's header row; text on a fill gets the theme color that
**  contrasts with it.
*/

import { readFileSync } from "node:fs"
import type { Document, Element } from "@xmldom/xmldom"
import type JSZip from "jszip"
import { inchToEmu } from "../core/model.js"
import { layoutTable } from "../core/table-grid.js"
import { SCHEME_COLORS, focusPoint, isSchemeColor, seriesTypeOf, type ChartData, type Dash, type ElementSpec, type Fill, type Paragraph,
    type RichText, type SchemeColor, type TableCell, type TextDirection } from "../schema/payloads.js"
import { setEffects, setLineFill, setRadius, setShapeFill } from "./effects.js"
import { fitImage, imageSize, type ImageSize } from "./image-size.js"
import { seriesOf } from "./chart.js"
import { placeSeries, seriesOnSecondary, type SeriesKind } from "./chart-groups.js"
import { BASELINE, finishText, runsOf, setClickLink, setColumns } from "./text.js"
import { ThemeResolver } from "./theme.js"
import { NS_A, elements, firstElement } from "./xml.js"

/*  the PptxGenJS surface used by pptc, typed structurally  */

/**  the subset of the PptxGenJS slide API used by pptc  */
export interface GenSlide {
    addText(text: unknown, opts: Record<string, unknown>): void
    addTable(rows: unknown[][], opts: Record<string, unknown>): void
    addChart(type: unknown, data: unknown[], opts: Record<string, unknown>): void
    addShape(type: unknown, opts: Record<string, unknown>): void
    addImage(opts: Record<string, unknown>): void
}

/**  the subset of the PptxGenJS root API used by pptc  */
export interface GenRoot {
    ChartType: Record<string, unknown>
    ShapeType: Record<string, unknown>
}

/**  OOXML `vert` value of each text direction (bodyPr and tcPr)  */
export const TEXT_DIRECTION_VERT: Record<TextDirection, string> = {
    horizontal: "horz",
    rotate90: "vert",
    rotate270: "vert270",
    stacked: "wordArtVert"
}

/**
 *  Theme colors for PptxGenJS. PptxGenJS writes only some theme slots
 *  and chart series colors always as RGB, so every theme color goes in as
 *  a hex token no element uses literally and is turned into its
 *  `a:schemeClr` on the generator output (`finish`).
 */
export class GenColors {
    /**  token (RRGGBB) to theme slot  */
    readonly tokens = new Map<string, SchemeColor>()
    /**  token (RRGGBB) of text without a color of its own: PptxGenJS
         colors such text black (table headers white), so it goes in as
         this token, whose fill `finish` removes -- the text then takes
         the color of the template  */
    readonly inherit: string
    private readonly byName = new Map<SchemeColor, string>()
    private readonly base: number

    /**
     *  Choose the token range for a set of element specs.
     *
     *  @param specs - every element of the apply (their hex colors and
     *                 texts must not collide with a token)
     *  @param palette - the deck's theme slots as RRGGBB (`readPalette`),
     *                   for the text color on a fill
     */
    constructor(specs: ElementSpec[], private palette: Partial<Record<SchemeColor, string>> = {}) {
        const used = new Set([ ...JSON.stringify(specs).matchAll(/[0-9A-Fa-f]{6}/g) ].map((m) => m[0].toUpperCase()))

        /*  one token per theme slot, then the inherit token: all distinct  */
        const size = SCHEME_COLORS.length + 1
        let base = 0x0C0FE0
        while ([ ...Array(size).keys() ].some((i) => used.has(GenColors.hex(base + i))))
            base += 0x20
        this.base = base
        this.inherit = GenColors.hex(base + SCHEME_COLORS.length)
    }

    /**
     *  Switch the palette for the elements generated next: the theme of
     *  the slide they go to.
     *
     *  @param palette - that slide's theme slots as RRGGBB (`readPalette`)
     */
    usePalette(palette: Partial<Record<SchemeColor, string>>): void {
        this.palette = palette
    }

    /**  RRGGBB of a number  */
    private static hex(n: number): string {
        return n.toString(16).toUpperCase().padStart(6, "0")
    }

    /**
     *  The color to hand to PptxGenJS.
     *
     *  @param color - a validated color (RRGGBB or theme slot)
     *  @returns the hex value, or the token of a theme slot
     */
    gen(color: string): string {
        if (!isSchemeColor(color))
            return color
        let token = this.byName.get(color)
        if (token === undefined) {
            token = GenColors.hex(this.base + this.byName.size)
            this.byName.set(color, token)
            this.tokens.set(token, color)
        }
        return token
    }

    /**
     *  The color of text without one of its own on a fill: the theme's
     *  dark or light slot (`dk1`, `lt1` -- absolute, not mapped), whichever
     *  contrasts more with the fill (a theme fill resolved by the palette).
     *  A transparent fill is judged as it shows: blended over the
     *  background (`bg1`) by its transparency.
     *
     *  @param fill - a validated fill: a color (RRGGBB or theme slot) or
     *               a gradient (judged by its stops' mean as they show)
     *  @param transparency - a solid fill's transparency in percent (0-100)
     *  @returns the color to hand to PptxGenJS (a token)
     */
    onFill(fill: Fill, transparency?: number): string {
        return this.gen(contrastSlot(fill, transparency, this.palette))
    }
}

/**
 *  The theme slot of text on a fill: `dk1` or `lt1` (absolute, not
 *  mapped), whichever contrasts more with the fill (a theme fill resolved
 *  by the palette, `dk1` when it does not resolve). A transparent fill is
 *  judged as it shows: blended over the background (`bg1`) by its
 *  transparency; a gradient by the mean of its stops as they show.
 *
 *  @param fill - a validated fill: a color (RRGGBB or theme slot) or a
 *                gradient
 *  @param transparency - a solid fill's transparency in percent (0-100)
 *  @param palette - the theme slots as RRGGBB (`readPalette`)
 *  @returns the theme slot of the text color
 */
export const contrastSlot = (fill: Fill, transparency: number | undefined,
    palette: Partial<Record<SchemeColor, string>>): "dk1" | "lt1" => {
    const dark = palette.dk1 ?? "000000"
    const light = palette.lt1 ?? "FFFFFF"
    const shownOf = (color: string, alpha: number | undefined): string | null => {
        const hex = (isSchemeColor(color) ? palette[color] : color) ?? null
        return hex === null || alpha === undefined || alpha <= 0 ? hex
            : blend(hex, palette.bg1 ?? light, Math.min(alpha, 100) / 100)
    }
    const shown = typeof fill === "string" ? [ shownOf(fill, transparency) ]
        : fill.gradient.stops.map((stop) => shownOf(stop.color, stop.transparency))
    if (shown.some((hex) => hex === null))
        return "dk1"
    const mean = [ 0, 2, 4 ].map((i) => Math.round((shown as string[]).reduce((sum, hex) => sum + parseInt(hex.slice(i, i + 2), 16), 0)
        / shown.length).toString(16).toUpperCase().padStart(2, "0")).join("")
    return contrast(mean, dark) >= contrast(mean, light) ? "dk1" : "lt1"
}

/**  an RRGGBB color shown over another with the given transparency (0-1)  */
const blend = (top: string, under: string, transparency: number): string =>
    [ 0, 2, 4 ].map((i) => {
        const c = parseInt(top.slice(i, i + 2), 16) * (1 - transparency) + parseInt(under.slice(i, i + 2), 16) * transparency
        return Math.round(c).toString(16).toUpperCase().padStart(2, "0")
    }).join("")

/**  the relative luminance of an RRGGBB color (WCAG)  */
const luminance = (hex: string): number => {
    const [ r, g, b ] = [ 0, 2, 4 ].map((i) => {
        const c = parseInt(hex.slice(i, i + 2), 16) / 255
        return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4
    }) as [ number, number, number ]
    return 0.2126 * r + 0.7152 * g + 0.0722 * b
}

/**  the contrast ratio of two RRGGBB colors (WCAG, 1-21)  */
const contrast = (a: string, b: string): number => {
    const [ hi, lo ] = [ luminance(a), luminance(b) ].sort((x, y) => y - x) as [ number, number ]
    return (hi + 0.05) / (lo + 0.05)
}

/**
 *  The theme slots of a slide as RRGGBB: the color scheme of its slide
 *  master's theme, `tx1`/`bg1`/`tx2`/`bg2` through the master's color
 *  map and the layout's and slide's overrides (`ThemeResolver.palette`).
 *
 *  @param zip - the deck archive
 *  @param slide - the slide part, the first master's slots without one
 *  @param themes - the theme resolver of the archive
 *  @returns the slots that resolve
 */
export const readPalette = async (zip: JSZip, slide?: string,
    themes = new ThemeResolver(zip)): Promise<Partial<Record<SchemeColor, string>>> => {
    const out: Partial<Record<SchemeColor, string>> = {}
    for (const [ slot, val ] of Object.entries(await themes.palette(slide)))
        if (isSchemeColor(slot) && /^[0-9A-F]{6}$/.test(val))
            out[slot] = val
    return out
}

/**
 *  Finish a generated slide or chart part: color tokens become their
 *  `a:schemeClr`, the fill of text without a color of its own goes (it
 *  inherits), a theme font (`+mj-lt`, `+mn-lt`) takes the theme's East
 *  Asian and complex-script font of its own (PptxGenJS copies the latin
 *  token there), and every paragraph keeps only its first `a:pPr` --
 *  PptxGenJS writes one per run, which is invalid after the first run.
 *
 *  @param doc - the part DOM (changed in place)
 *  @param tokens - the color tokens of the apply
 *  @param inherit - the token of text without a color, null for none
 *  @returns true when the part changed
 */
export const finishGenerated = (doc: Document, tokens: Map<string, SchemeColor>, inherit: string | null = null): boolean => {
    let changed = false
    for (const clr of elements(doc, "a:srgbClr")) {
        const val = (clr.getAttribute("val") ?? "").toUpperCase()
        const fill = clr.parentNode as Element | null
        if (val === inherit && fill !== null && fill.nodeName === "a:solidFill") {
            fill.parentNode?.removeChild(fill)
            changed = true
            continue
        }
        const slot = tokens.get(val)
        if (slot === undefined)
            continue
        const scheme = doc.createElementNS(NS_A, "a:schemeClr")
        scheme.setAttribute("val", slot)
        while (clr.firstChild !== null)
            scheme.appendChild(clr.firstChild)
        clr.parentNode?.replaceChild(scheme, clr)
        changed = true
    }
    for (const [ tag, script ] of [ [ "a:ea", "ea" ], [ "a:cs", "cs" ] ] as const)
        for (const font of elements(doc, tag)) {
            const token = /^\+(mj|mn)-lt$/.exec(font.getAttribute("typeface") ?? "")
            if (token !== null) {
                font.setAttribute("typeface", `+${token[1] as string}-${script}`)
                changed = true
            }
        }
    for (const p of elements(doc, "a:p"))
        for (const pPr of elements(p, "a:pPr").filter((el) => el.parentNode === p).slice(1)) {
            p.removeChild(pPr)
            changed = true
        }
    return changed
}

/**  map pptc chart types to PptxGenJS chart types with stacking options  */
const chartType = (gen: GenRoot, type: ChartData["type"]): { type: unknown, extra: Record<string, unknown> } => {
    const map: Record<ChartData["type"], [string, Record<string, unknown>]> = {
        bar: ["bar", { barDir: "bar" }],
        barStacked: ["bar", { barDir: "bar", barGrouping: "stacked" }],
        column: ["bar", { barDir: "col" }],
        columnStacked: ["bar", { barDir: "col", barGrouping: "stacked" }],
        line: ["line", { lineDataSymbol: "none" }],
        lineMarkers: ["line", { lineDataSymbol: "circle" }],
        pie: ["pie", {}],
        doughnut: ["doughnut", {}],
        area: ["area", {}],
        areaStacked: ["area", { barGrouping: "stacked" }],
        radar: ["radar", {}],
        scatter: ["scatter", { lineSize: 0 }],
        bubble: ["bubble", {}]
    }
    const entry = map[type]
    return { type: gen.ChartType[entry[0]], extra: entry[1] }
}

/**  convert rich text to the PptxGenJS text-run array form; every run
     carries its language (run, else paragraph, else the element's).
     Paragraph properties go on every run of the paragraph (PptxGenJS
     starts a new paragraph when they change), the bullet on its first
     run only (PptxGenJS starts a new paragraph at every bulleted run). A
     vertical tab is a line break inside the paragraph: the run is split
     there, the next piece breaks the line before it (`a:br`).  */
const genTextRuns = (text: RichText, lang: string, colors: GenColors): unknown => {
    if (typeof text === "string" && !text.includes("\v"))
        return text
    const paragraphs: Paragraph[] = typeof text === "string" ? text.split("\n").map((line) => ({ text: line })) : text
    const out: Record<string, unknown>[] = []
    for (const p of paragraphs) {
        const runs = runsOf(p)
        runs.forEach((r, i) => {
            const options = {
                lang: r.lang ?? p.lang ?? lang,
                ...(r.bold !== undefined && { bold: r.bold }),
                ...(r.italic !== undefined && { italic: r.italic }),
                ...(r.underline === true && { underline: { style: "sng" } }),
                ...(r.strike === true && { strike: "sngStrike" }),
                /*  PptxGenJS writes baseline * 50 (1/1000 %)  */
                ...(r.superscript === true && { baseline: BASELINE.superscript / 50 }),
                ...(r.subscript === true && { baseline: BASELINE.subscript / 50 }),
                ...(r.size !== undefined && { fontSize: r.size }),
                ...(r.font !== undefined && { fontFace: r.font }),
                ...(r.color !== undefined && { color: colors.gen(r.color) }),
                ...(r.highlight !== undefined && { highlight: colors.gen(r.highlight) }),
                ...("hyperlink" in r && r.hyperlink !== undefined && { hyperlink: { url: r.hyperlink } }),
                ...(p.level !== undefined && { indentLevel: p.level }),
                ...(p.alignment !== undefined && { align: p.alignment }),
                ...(p.spaceBefore !== undefined && { paraSpaceBefore: p.spaceBefore }),
                ...(p.spaceAfter !== undefined && { paraSpaceAfter: p.spaceAfter }),
                ...(p.lineSpacing !== undefined && { lineSpacingMultiple: p.lineSpacing })
            }
            const pieces = r.text.split("\v")
            pieces.forEach((piece, k) => {
                out.push({
                    text: piece,
                    options: {
                        breakLine: i === runs.length - 1 && k === pieces.length - 1,
                        ...options,
                        ...(k > 0 && { softBreakBefore: true }),
                        ...(i === 0 && k === 0 && p.bullet !== undefined
                            && { bullet: p.bullet === "number" ? { type: "number" } : p.bullet })
                    }
                })
            })
        })
    }
    return out
}

/**  PptxGenJS options of a textbox or shape body: anchoring, inner margin
     (PptxGenJS: points as [left, right, bottom, top]) and text direction  */
const boxTextOptions = (el: Extract<ElementSpec, { type: "textbox" | "shape" }>): Record<string, unknown> => {
    const out: Record<string, unknown> = {}
    if (el.valign !== undefined)
        out.valign = el.valign
    if (el.margin !== undefined) {
        const [ l, t, r, b ] = typeof el.margin === "number" ? [ el.margin, el.margin, el.margin, el.margin ] : el.margin
        out.margin = [ l * 72, r * 72, b * 72, t * 72 ]
    }
    if (el.textDirection !== undefined)
        out.vert = TEXT_DIRECTION_VERT[el.textDirection]
    return out
}

/**  build PptxGenJS table rows including header styling, column
     alignment and styled, merged cells; PptxGenJS does not pass a
     table's language on to its cells, so every cell carries it. A table
     with a table style gets no header format of pptc's own (bold, white
     on dark gray): only the fills and colours the payload gives, so the
     style draws the rest  */
const genTableRows = (el: Extract<ElementSpec, { type: "table" }>, lang: string, colors: GenColors): unknown[][] => {
    const data = el.data
    const header = data.headers !== undefined ? 1 : 0
    const rows: unknown[][] = [ ...(data.headers !== undefined ? [ data.headers ] : []), ...data.rows ]
    const grid = layoutTable(rows)
    return rows.map((row, r) => row.map((cell, k) => {
        const styled = typeof cell === "object" ? cell as TableCell : null
        const options: Record<string, unknown> = { lang }

        /*  text on a fill contrasts with it (the default header keeps its
            documented white), else it inherits  */
        let fill: string | null = null
        const themed = el.style !== undefined
        if (r < header) {
            const headerBg = data.style?.headerBg
            if (!themed)
                options.bold = true
            if (!themed || headerBg !== undefined || data.style?.headerFg !== undefined)
                options.color = colors.gen(data.style?.headerFg ?? (headerBg === undefined ? "FFFFFF" : colors.onFill(headerBg)))
            fill = headerBg ?? (themed ? null : "333333")
        }
        else if (data.style?.altRowBg !== undefined && (r - header) % 2 === 1)
            fill = data.style.altRowBg
        if (styled?.fill !== undefined)
            fill = styled.fill
        const transparency = styled?.fill !== undefined ? styled.transparency : undefined
        if (fill !== null)
            options.fill = { color: colors.gen(fill), ...(transparency !== undefined && { transparency }) }
        if (r >= header && fill !== null)
            options.color = colors.onFill(fill, transparency)
        else if (r < header && styled?.fill !== undefined && data.style?.headerFg === undefined)
            options.color = colors.onFill(styled.fill, transparency)
        const col = typeof grid === "string" ? k : grid.cells[r]?.[k]?.col ?? k
        const align = styled?.align ?? el.colAlign?.[col]
        if (align !== undefined)
            options.align = align
        if (styled !== null) {
            if (styled.bold !== undefined)
                options.bold = styled.bold
            if (styled.color !== undefined)
                options.color = colors.gen(styled.color)
            if (styled.valign !== undefined)
                options.valign = styled.valign
            if (styled.colspan !== undefined && styled.colspan > 1)
                options.colspan = styled.colspan
            if (styled.rowspan !== undefined && styled.rowspan > 1)
                options.rowspan = styled.rowspan
            if (styled.textDirection !== undefined)
                options.textDirection = TEXT_DIRECTION_VERT[styled.textDirection]
        }
        return { text: genTextRuns(styled !== null ? styled.text : String(cell), lang, colors), options }
    }))
}

/**  default series color cycle when the payload specifies none  */
export const DEFAULT_COLORS = ["4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646"]

/**
 *  The colours PptxGenJS gets for a chart: the payload's (else the default
 *  cycle) repeated until they cover every series and category. PptxGenJS
 *  cycles them for the series' fills and lines, but gives a marker (line,
 *  radar, scatter) or a pie or doughnut slice beyond the list a random
 *  one (`Math.random`); the repeated list gives it the colour of the same
 *  cycle -- the series' or slice's place in it, deterministically. A list
 *  as long as needed is passed as it is (the output does not change).
 *
 *  @param data - the chart payload
 *  @param colors - the color tokens of the apply
 *  @returns the colours, a whole number of cycles
 */
export const chartColorCycle = (data: ChartData, colors: GenColors): string[] => {
    const cycle = (data.colors ?? DEFAULT_COLORS).map((c) => colors.gen(c))
    const need = Math.max(data.series.length, data.categories?.length ?? 0,
        ...data.series.map((s) => Math.max(s.values?.length ?? 0, s.y?.length ?? 0)))
    const out = [ ...cycle ]
    while (cycle.length > 0 && out.length < need)
        out.push(...cycle)
    return out
}

/**  OOXML data-label positions of the pptc names  */
const LABEL_POS: Record<string, string> = {
    center: "ctr", insideEnd: "inEnd", insideBase: "inBase", outsideEnd: "outEnd",
    bestFit: "bestFit", left: "l", right: "r", above: "t", below: "b"
}

/**  PptxGenJS options of a chart's legend, labels and axes  */
const chartOptions = (c: ChartData): Record<string, unknown> => {
    const out: Record<string, unknown> = {
        showLegend: typeof c.legend === "string" || (c.legend ?? !["pie", "doughnut"].includes(c.type)),
        legendPos: typeof c.legend === "string" ? { top: "t", bottom: "b", left: "l", right: "r" }[c.legend] : "b"
    }
    if (c.labels !== undefined) {
        const percent = c.labels.percent === true
        out.showValue = c.labels.value ?? !percent
        out.showPercent = percent
        if (c.labels.format !== undefined)
            out.dataLabelFormatCode = c.labels.format
        /*  outside end is PowerPoint's own default of clustered bars, and
            PptxGenJS 4.0.1 drops it for them: written by leaving it out  */
        const clustered = (c.type === "bar" || c.type === "column") && c.stacked === undefined
        if (c.labels.position !== undefined && !(clustered && c.labels.position === "outsideEnd"))
            out.dataLabelPosition = LABEL_POS[c.labels.position]
    }
    if (c.stacked === "percent") {
        out.barGrouping = "percentStacked"
        out.valAxisLabelFormatCode = "0%"
    }
    const { x, y } = c.axes ?? {}
    if (x?.title !== undefined)
        Object.assign(out, { showCatAxisTitle: true, catAxisTitle: x.title })
    if (x?.min !== undefined)
        out.catAxisMinVal = x.min
    if (x?.max !== undefined)
        out.catAxisMaxVal = x.max
    if (y?.title !== undefined)
        Object.assign(out, { showValAxisTitle: true, valAxisTitle: y.title })
    if (y?.min !== undefined)
        out.valAxisMinVal = y.min
    if (y?.max !== undefined)
        out.valAxisMaxVal = y.max
    if (y?.format !== undefined)
        out.valAxisLabelFormatCode = y.format
    if (c.smooth !== undefined)
        out.lineSmooth = c.smooth
    if (c.holeSize !== undefined)
        out.holeSize = c.holeSize
    return out
}

/**
 *  Finish a generated chart part: PptxGenJS writes the y axis number
 *  format onto the x value axis of a scatter or bubble chart as well; the
 *  x axis gets its own (`General` unless `axes.x.format` is given). An
 *  area chart gets its grouping, which PptxGenJS 4.0.1 writes for
 *  `stacked` only (percent-stacked areas would draw as standard ones). A
 *  combination chart is generated as a chart of its type: the series of
 *  another type or on the secondary axis then move into their groups
 *  (`chart-groups.ts`), the secondary axis takes `axes.y2`.
 *
 *  @param doc - the chart part DOM (changed in place)
 *  @param chart - the chart payload
 *  @returns true when the part changed
 */
export const finishChart = (doc: Document, chart: ChartData): boolean => {
    let changed = false
    if (chart.type === "area" || chart.type === "areaStacked") {
        const grouping = chart.stacked === "percent" ? "percentStacked" : chart.type === "areaStacked" ? "stacked" : null
        for (const area of grouping === null ? [] : elements(doc, "c:areaChart")) {
            let el = firstElement(area, "c:grouping")
            if (el === null) {
                /*  the first child of c:areaChart (before c:varyColors)  */
                el = doc.createElementNS(area.namespaceURI, "c:grouping")
                area.insertBefore(el, area.firstChild)
            }
            if (el.getAttribute("val") !== grouping) {
                el.setAttribute("val", grouping as string)
                changed = true
            }
        }
    }
    /*  a combination: the series of another type or on the secondary
        axis move into their groups  */
    if (chart.series.some((s) => s.type !== undefined || s.axis !== undefined))
        changed = placeSeries(doc, seriesOf(doc), chart.series.map((s) => ({
            type: (s.type ?? seriesTypeOf(chart.type)) as SeriesKind,
            axis: s.axis ?? "primary"
        })), { smooth: chart.smooth, markers: chart.type === "lineMarkers", y2: chart.axes?.y2 }) || changed
    /*  the labels of the secondary axis' series in its format (else their
        own): the chart's label format of PptxGenJS (#,##0) suits the
        primary axis' numbers only  */
    if (chart.labels !== undefined && chart.labels.format === undefined)
        for (const ser of seriesOf(doc).filter(seriesOnSecondary))
            for (const numFmt of [ ...elements(ser, "c:dLbls"), ...elements(ser.parentNode as Element, "c:dLbls")
                .filter((d) => d.parentNode === ser.parentNode) ].flatMap((d) => elements(d, "c:numFmt"))) {
                numFmt.setAttribute("formatCode", chart.axes?.y2?.format ?? "General")
                numFmt.setAttribute("sourceLinked", "0")
            }
    if (chart.type !== "scatter" && chart.type !== "bubble")
        return changed
    /*  PptxGenJS writes the x axis first  */
    const numFmt = elements(doc, "c:valAx").map((ax) => firstElement(ax, "c:numFmt"))[0] ?? null
    if (numFmt === null)
        return false
    const format = chart.axes?.x?.format
    numFmt.setAttribute("formatCode", format ?? "General")
    numFmt.setAttribute("sourceLinked", format !== undefined ? "0" : "1")
    return true
}

/**  the pixel size of an image file, null when unreadable  */
const fileImageSize = (file: string): ImageSize | null => {
    try {
        return imageSize(readFileSync(file))
    }
    catch {
        return null
    }
}

/**  the frame of an image element in EMU, null without explicit size  */
const imageBox = (el: Extract<ElementSpec, { type: "image" }>): { x: number, y: number, w: number, h: number } | null =>
    el.frame.w === undefined || el.frame.h === undefined ? null
        : { x: inchToEmu(el.frame.x), y: inchToEmu(el.frame.y), w: inchToEmu(el.frame.w), h: inchToEmu(el.frame.h) }

/**  the table style options of `a:tblPr`, in schema order  */
const BANDING = [ "firstRow", "firstCol", "lastRow", "lastCol", "bandRow", "bandCol" ] as const

/**  the cell borders of `a:tcPr`  */
const CELL_BORDERS = [ "a:lnL", "a:lnR", "a:lnT", "a:lnB" ]

/**  finish a generated table: its style options -- a table with headers
     has a header row (PowerPoint's Header Row option, which el.set
     addRows cannot insert above), a styled one banded rows, unless
     `banding` says otherwise -- and its style; a styled table without a
     `border` loses the empty cell borders PptxGenJS writes, which would
     hide the style's  */
const finishTable = (shape: Element, el: Extract<ElementSpec, { type: "table" }>): void => {
    /*  a gradient text of a cell (PptxGenJS writes none): the cells a
        span covers are left out of the payload and marked merged here  */
    const rows: unknown[][] = [ ...(el.data.headers !== undefined ? [ el.data.headers ] : []), ...el.data.rows ]
    elements(shape, "a:tr").forEach((tr, r) => {
        const tcs = elements(tr, "a:tc").filter((tc) => tc.parentNode === tr && !tc.hasAttribute("hMerge") && !tc.hasAttribute("vMerge"))
        rows[r]?.forEach((cell, k) => {
            const text = typeof cell === "object" && cell !== null ? (cell as TableCell).text : null
            const txBody = tcs[k] === undefined ? null : firstElement(tcs[k] as Element, "a:txBody")
            if (Array.isArray(text) && txBody !== null
                && text.some((p) => p.gradient !== undefined || p.runs?.some((run) => run.gradient !== undefined) === true))
                finishText(txBody, text)
        })
    })
    const tblPr = firstElement(shape, "a:tblPr")
    if (tblPr === null)
        return
    const flags: Record<typeof BANDING[number], boolean> = {
        firstRow: el.banding?.firstRow ?? el.data.headers !== undefined,
        firstCol: el.banding?.firstCol ?? false,
        lastRow: el.banding?.lastRow ?? false,
        lastCol: el.banding?.lastCol ?? false,
        bandRow: el.banding?.bandRow ?? el.style !== undefined,
        bandCol: el.banding?.bandCol ?? false
    }
    for (const flag of BANDING)
        if (flags[flag])
            tblPr.setAttribute(flag, "1")
    if (el.style === undefined)
        return
    const doc = shape.ownerDocument as Document
    const id = doc.createElementNS(NS_A, "a:tableStyleId")
    id.appendChild(doc.createTextNode(el.style))
    tblPr.appendChild(id)
    if (el.data.style?.border === undefined)
        for (const tcPr of elements(shape, "a:tcPr"))
            for (const tag of CELL_BORDERS)
                for (const ln of elements(tcPr, tag).filter((c) => c.parentNode === tcPr))
                    tcPr.removeChild(ln)
}

/**
 *  Finish a generated shape after its move into the target slide: its
 *  alt text and title are the element's own -- PptxGenJS describes a
 *  picture by its local file path (a chart by ""), which never leaves
 *  pptc --, a box or shape gets its click target and what PptxGenJS cannot
 *  write of its text (indents, tab stops, character spacing, capitals,
 *  columns), a table with headers
 *  its header row, and a picture with `fit: crop` or `contain` its
 *  `a:srcRect` in the unchanged frame (the same fit as picture
 *  placeholders: positive insets crop -- centred, or at the `focus` --,
 *  negative ones letterbox).
 *
 *  @param shape - the moved shape element (changed in place)
 *  @param el - the element payload it was generated from
 */
export const finishShape = (shape: Element, el: ElementSpec): void => {
    const cNvPr = firstElement(shape, "p:cNvPr")
    for (const [ attr, value ] of [ [ "descr", el.altText ], [ "title", el.title ] ] as const)
        if (value !== undefined && value !== "")
            cNvPr?.setAttribute(attr, value)
        else
            cNvPr?.removeAttribute(attr)

    /*  the click target of a box or shape (PptxGenJS links runs and
        pictures only); wired with the slide's other links  */
    if ((el.type === "textbox" || el.type === "shape") && el.hyperlink !== undefined)
        setClickLink(shape, el.hyperlink)

    /*  what PptxGenJS cannot write of a box's text: indents, tab stops,
        character spacing, capitals, columns  */
    const txBody = el.type === "textbox" || el.type === "shape" ? firstElement(shape, "p:txBody") : null
    if (txBody !== null && (el.type === "textbox" || el.type === "shape")) {
        if (el.text !== undefined)
            finishText(txBody, el.text)
        setColumns(txBody, el.columns, el.columnGap)
    }

    /*  the design fields PptxGenJS cannot write: gradient fills and
        outlines, shadow and glow, the corner radius  */
    const spPr = firstElement(shape, "p:spPr")
    if (spPr !== null) {
        const ln = firstElement(spPr, "a:ln")
        if ((el.type === "textbox" || el.type === "shape") && el.fill !== undefined && typeof el.fill !== "string")
            setShapeFill(spPr, el.fill)
        const outline = el.type === "textbox" || el.type === "shape" ? el.border : el.type === "connector" ? el.color : undefined
        if (outline !== undefined && typeof outline !== "string" && ln !== null)
            setLineFill(ln, outline)
        if ((el.type === "textbox" || el.type === "shape" || el.type === "image") && (el.shadow !== undefined || el.glow !== undefined))
            setEffects(spPr, el.shadow, el.glow)
        if (el.type === "shape" && el.radius !== undefined) {
            const ext = firstElement(spPr, "a:ext")
            setRadius(spPr, el.radius, Math.min(Number(ext?.getAttribute("cx") ?? "0"), Number(ext?.getAttribute("cy") ?? "0")))
        }
    }

    if (el.type === "table")
        finishTable(shape, el)
    if (el.type !== "image" || (el.fit !== "crop" && el.fit !== "contain"))
        return
    const box = imageBox(el)
    const crop = box === null ? null : fitImage(box, fileImageSize(el.path), el.fit, el.focus === undefined ? null : focusPoint(el.focus))
    const blipFill = firstElement(shape, "p:blipFill")
    if (crop === null || blipFill === null)
        return
    const srcRect = (shape.ownerDocument as Document).createElementNS(NS_A, "a:srcRect")
    for (const [ side, value ] of Object.entries(crop))
        if (value !== 0)
            srcRect.setAttribute(side, String(value))
    for (const old of elements(blipFill, "a:srcRect"))
        blipFill.removeChild(old)
    blipFill.insertBefore(srcRect, firstElement(blipFill, "a:stretch") ?? firstElement(blipFill, "a:tile"))
}

/**  the colour PptxGenJS writes an outline in: a solid one, or a
     gradient's first stop -- `finishShape` writes the gradient  */
const lineColor = (fill: Fill | undefined): string | undefined =>
    fill === undefined ? undefined : typeof fill === "string" ? fill : fill.gradient.stops[0]?.color

/**
 *  The OOXML preset dash (`a:prstDash@val`) of a dash style.
 *
 *  @param dash - the dash style as el.add / el.set name it
 *  @returns the preset dash value
 */
export const ooxmlDash = (dash: Dash): string =>
    dash.startsWith("long") ? `lg${dash.slice(4)}` : dash

/**
 *  Render one validated element onto a PptxGenJS slide.
 *
 *  @param slide - PptxGenJS generator slide
 *  @param gen - PptxGenJS root object (enums)
 *  @param el - validated element payload
 *  @param lang - the language of text that states none (the deck language);
 *                always passed, as PptxGenJS writes `en-US` otherwise
 *  @param colors - the color tokens of the apply (theme colors)
 */
export const addElement = (slide: GenSlide, gen: GenRoot, el: ElementSpec, lang: string, colors: GenColors): void => {
    if (el.type === "connector") {
        /*  a glued end is placed by the engine (inplace/connectors)  */
        const from = Array.isArray(el.from) ? el.from : [ 0, 0 ] as const
        const to = Array.isArray(el.to) ? el.to : [ 0, 0 ] as const
        const x = Math.min(from[0], to[0])
        const y = Math.min(from[1], to[1])
        const arrow = (a: string | undefined): string | null => a === undefined || a === "none" ? null : a
        slide.addShape(gen.ShapeType["line"], {
            x, y,
            w: Math.abs(to[0] - from[0]),
            h: Math.abs(to[1] - from[1]),
            flipH: to[0] < from[0],
            flipV: to[1] < from[1],
            line: {
                color: colors.gen(lineColor(el.color) ?? "4A4A4A"),
                width: el.widthPt ?? 1.5,
                ...(el.dash !== undefined && el.dash !== "solid" && { dashType: ooxmlDash(el.dash) }),
                /*  the flips keep the path start at `from`: head = start  */
                ...(arrow(el.startArrow) !== null && { beginArrowType: arrow(el.startArrow) }),
                ...(arrow(el.endArrow) !== null && { endArrowType: arrow(el.endArrow) })
            }
        })
        return
    }
    const frame = {
        x: el.frame.x, y: el.frame.y,
        ...(el.frame.w !== undefined && { w: el.frame.w }),
        ...(el.frame.h !== undefined && { h: el.frame.h }),
        ...(el.frame.rotation !== undefined && { rotate: el.frame.rotation })
    }
    switch (el.type) {
        case "textbox":
            slide.addText(genTextRuns(el.text, el.lang ?? lang, colors), {
                ...frame,
                lang: el.lang ?? lang,
                /*  text on a fill contrasts with it, else it inherits  */
                color: el.fill !== undefined ? colors.onFill(el.fill, el.transparency) : colors.inherit,
                valign: "top",
                ...boxTextOptions(el),
                ...(typeof el.fill === "string" && { fill: { color: colors.gen(el.fill),
                    ...(el.transparency !== undefined && { transparency: el.transparency }) } }),
                ...(el.border !== undefined && { line: { color: colors.gen(lineColor(el.border) as string), width: el.borderPt ?? 1,
                    ...(el.dash !== undefined && { dashType: ooxmlDash(el.dash) }) } })
            })
            break
        case "table": {
            const st = el.data.style
            /*  a table style draws the borders unless the payload gives one  */
            const opts: Record<string, unknown> = {
                ...frame,
                ...((el.style === undefined || st?.border !== undefined)
                    && { border: { type: "solid", color: colors.gen(st?.border ?? "ACACAC"), pt: 0.5 } }),
                color: colors.inherit,
                valign: "middle"
            }
            if (st?.fontSize !== undefined)
                opts.fontSize = st.fontSize
            if (el.textDirection !== undefined)
                opts.textDirection = TEXT_DIRECTION_VERT[el.textDirection]
            /*  column widths in inches, scaled to an explicit frame width  */
            if (el.colWidths !== undefined) {
                const sum = el.colWidths.reduce((a, b) => a + b, 0)
                const w = el.frame.w ?? sum
                opts.w = w
                opts.colW = el.colWidths.map((c) => c * w / sum)
            }
            /*  fixed header/row heights -> uniform tables across the deck  */
            if (st?.headerHeight !== undefined || st?.rowHeight !== undefined) {
                const hh = st.headerHeight ?? st.rowHeight
                const rh = st.rowHeight ?? st.headerHeight
                const heights: number[] = []
                if (el.data.headers !== undefined)
                    heights.push(hh as number)
                for (let i = 0; i < el.data.rows.length; i++)
                    heights.push(rh as number)
                opts.rowH = heights
            }
            slide.addTable(genTableRows(el, el.lang ?? lang, colors), opts)
            break
        }
        case "chart": {
            const { type, extra } = chartType(gen, el.data.type)
            const isXY = el.data.type === "scatter" || el.data.type === "bubble"
            /*  scatter/bubble: PptxGenJS takes the shared x values as the
                first series, the y values (and bubble sizes) after it  */
            const data = isXY
                ? [ { name: "X", values: el.data.series[0]?.x ?? [] }, ...el.data.series.map((s) => ({
                    name: s.name,
                    values: s.y ?? [],
                    ...(s.size !== undefined && { sizes: s.size })
                })) ]
                : el.data.series.map((s) => ({
                    name: s.name,
                    labels: (el.data.categories ?? []).map(String),
                    values: s.values ?? []
                }))
            slide.addChart(type, data, {
                ...frame, ...extra,
                chartColors: chartColorCycle(el.data, colors),
                ...chartOptions(el.data),
                ...(el.data.title !== undefined && { showTitle: true, title: el.data.title }),
                ...(el.data.fontSize !== undefined && { catAxisLabelFontSize: el.data.fontSize, valAxisLabelFontSize: el.data.fontSize })
            })
            break
        }
        case "shape":
            slide.addText(el.text === undefined ? "" : genTextRuns(el.text, el.lang ?? lang, colors), {
                ...frame,
                lang: el.lang ?? lang,
                shape: gen.ShapeType[el.shape],
                align: "center",
                ...boxTextOptions(el),
                ...(typeof el.fill === "string" && { fill: { color: colors.gen(el.fill),
                    ...(el.transparency !== undefined && { transparency: el.transparency }) } }),
                ...(el.border !== undefined && { line: { color: colors.gen(lineColor(el.border) as string), width: el.borderPt ?? 1,
                    ...(el.dash !== undefined && { dashType: ooxmlDash(el.dash) }) } }),
                /*  a line is nothing but its outline (PptxGenJS needs one):
                    without a border, the connector's default stroke  */
                ...(el.border === undefined && el.shape === "line" && { line: { color: colors.gen("4A4A4A"), width: el.borderPt ?? 1.5,
                    ...(el.dash !== undefined && { dashType: ooxmlDash(el.dash) }) } }),
                color: el.fontColor !== undefined ? colors.gen(el.fontColor)
                    : el.fill !== undefined ? colors.onFill(el.fill, el.transparency) : colors.inherit,
                ...(el.fontSize !== undefined && { fontSize: el.fontSize })
            })
            break
        case "image":
            /*  the frame as given; crop and contain: finishShape  */
            slide.addImage({
                path: el.path,
                ...frame,
                ...(el.hyperlink !== undefined && { hyperlink: { url: el.hyperlink } })
            })
            break
    }
}
