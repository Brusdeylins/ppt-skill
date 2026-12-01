/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/inplace/chart-data: el.set `data` on an existing chart -- pptc's
**  own or one made in PowerPoint or Excel. The caches of its part are
**  rewritten series by series (name, categories, values, point count);
**  a series beyond the old ones is cloned from the last one (its format,
**  the next colour), trailing ones go; the formulas point at the new cell
**  ranges and the embedded workbook's cells follow, so PowerPoint's "Edit
**  Data" shows the new data. Type, axes, labels, formatting, legend and
**  extensions stay -- a series given a `type` or `axis` moves into the
**  group of that type and axis (`chart-groups.ts`).
*/

import type { Document, Element } from "@xmldom/xmldom"
import { PptcError } from "../../infra/errors.js"
import type { ChartDataPatch } from "../../schema/payloads.js"
import { isXyGroup, multiLevel, seriesOf, valOf, type DataRole } from "../chart.js"
import { placeSeries, placementOf } from "../chart-groups.js"
import { DEFAULT_COLORS } from "../elements.js"
import { bytesOf } from "../parts.js"
import { NS_R, childOf, childrenOf, elements, firstElement } from "../xml.js"
import type { Package } from "./package.js"
import { type Box, type SheetEdit, colIndex, colLetters, editWorkbook } from "./workbook.js"

/**  the DrawingML chart namespace  */
const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"

/**  the reference and literal elements of a data source  */
const SOURCES = [ "c:strRef", "c:numRef", "c:multiLvlStrRef", "c:strLit", "c:numLit" ]

/**  the elements following each data source in a series (schema order)  */
const FOLLOWERS: Record<DataRole, string[]> = {
    "c:cat": [ "c:val", "c:smooth", "c:shape", "c:extLst" ],
    "c:val": [ "c:smooth", "c:shape", "c:extLst" ],
    "c:xVal": [ "c:yVal", "c:smooth", "c:bubbleSize", "c:bubble3D", "c:extLst" ],
    "c:yVal": [ "c:smooth", "c:bubbleSize", "c:bubble3D", "c:extLst" ],
    "c:bubbleSize": [ "c:bubble3D", "c:extLst" ]
}

/**  the chart groups whose points are coloured one by one  */
const VARIED = [ "c:pieChart", "c:pie3DChart", "c:doughnutChart", "c:ofPieChart" ]

/**  a cell range of a formula: its sheet as written and as named,
     columns 0-based, rows 1-based  */
interface Range { sheet: string, name: string, c1: number, r1: number, c2: number, r2: number }

/**  a formula naming one cell range (`Sheet1!$A$2:$A$5`, `'My data'!$B$1`)  */
const FORMULA = /^\s*(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?\s*$/

/**  parse a formula, null when it is not a single cell range  */
const parseRange = (f: string): Range | null => {
    const m = FORMULA.exec(f)
    if (m === null)
        return null
    const [ , quoted, plain, a, r1, b, r2 ] = m as unknown as [ string, string | undefined, string | undefined,
        string, string, string | undefined, string | undefined ]
    const c1 = colIndex(a)
    const c2 = b === undefined ? c1 : colIndex(b)
    const row1 = Number(r1)
    const row2 = r2 === undefined ? row1 : Number(r2)
    return { sheet: quoted !== undefined ? `'${quoted}'` : (plain as string).trim(),
        name: quoted !== undefined ? quoted.replace(/''/g, "'") : (plain as string).trim(),
        c1: Math.min(c1, c2), r1: Math.min(row1, row2), c2: Math.max(c1, c2), r2: Math.max(row1, row2) }
}

/**  where a chart's data lies on its sheet: a line (a column, or a row
     when the series run in rows) per data source, the points along it
     from `first` on, the series names at position `header`  */
interface Layout {
    sheet: string
    name: string
    byRows: boolean
    first: number
    header: number | null
    /**  the line of the categories (category charts) when they are written  */
    cat: number | null
    /**  per series, the line of each data source and of its name (`c:tx`)  */
    lines: Map<Element, Map<string, number>>
    /**  the cells the old formulas cover (`line,pos`)  */
    old: Set<string>
    /**  the old data block in sheet cells  */
    before: Box
}

/**  a cell of a layout as sheet column and row  */
const cellOf = (layout: Pick<Layout, "byRows">, line: number, pos: number): { col: number, row: number } =>
    layout.byRows ? { col: pos, row: line } : { col: line, row: pos }

/**  the absolute reference of a cell range along one line  */
const rangeRef = (layout: Layout, line: number, from: number, to: number): string => {
    const a = cellOf(layout, line, from)
    const b = cellOf(layout, line, to)
    const ref = (c: { col: number, row: number }): string => `$${colLetters(c.col)}$${c.row}`
    return `${layout.sheet}!${ref(a)}${from === to ? "" : `:${ref(b)}`}`
}

/**  the data sources of a series in write order  */
const rolesOf = (ser: Element): DataRole[] => {
    const group = ser.parentNode as Element
    if (!isXyGroup(group))
        return [ "c:cat", "c:val" ]
    return group.nodeName === "c:bubbleChart" ? [ "c:xVal", "c:yVal", "c:bubbleSize" ] : [ "c:xVal", "c:yVal" ]
}

/**  the formula of a data source or name, undefined for a literal (or
     none), null when it is unreadable  */
const formulaOf = (source: Element | null): string | null | undefined => {
    const ref = childOf(source, [ "c:strRef", "c:numRef", "c:multiLvlStrRef" ])
    if (ref === null)
        return undefined
    const f = childOf(ref, [ "c:f" ])?.textContent ?? ""
    return f.trim() === "" ? null : f
}

/**
 *  Where the chart's data lies on its sheet, read from the formulas of
 *  its series: one sheet, the series in columns (or rows), every data
 *  source along one line, all starting at the same point, the names at
 *  one position. Null when the formulas do not describe such a table.
 *
 *  @param series - the chart's series in plot order
 *  @param keepCat - whether the categories stay (their cells too)
 *  @returns the layout, null when there is none pptc can rewrite
 */
const analyze = (series: Element[], keepCat: boolean): Layout | null => {
    const refs: { ser: Element, role: string, range: Range }[] = []
    for (const ser of series)
        for (const role of [ "c:tx", ...rolesOf(ser) ]) {
            const f = formulaOf(childOf(ser, [ role ]))
            if (f === null)
                return null
            if (f === undefined)
                continue
            const range = parseRange(f)
            if (range === null)
                return null
            refs.push({ ser, role, range })
        }
    if (refs.length === 0)
        return null
    const { sheet, name } = refs[0]?.range as Range
    if (refs.some((r) => r.range.name !== name))
        return null
    const isCat = (r: { role: string }): boolean => r.role === "c:cat"
    const data = refs.filter((r) => r.role !== "c:tx" && !isCat(r))
    const long = data.find((r) => r.range.c1 !== r.range.c2 || r.range.r1 !== r.range.r2)?.range
    const byRows = long !== undefined && long.r1 === long.r2
    const lineOf = (r: Range): number | null =>
        byRows ? (r.r1 === r.r2 ? r.r1 : null) : (r.c1 === r.c2 ? r.c1 : null)
    const fromOf = (r: Range): number => byRows ? r.c1 : r.r1
    const toOf = (r: Range): number => byRows ? r.c2 : r.r2
    const old = new Set<string>()
    const lines = new Map<Element, Map<string, number>>()
    let first: number | null = null
    let header: number | null = null
    let cat: number | null = null
    let lo = Infinity
    let hi = -Infinity
    for (const { ser, role, range } of refs) {
        /*  kept categories (multi-level ones span several lines) only
            frame the old block  */
        if (isCat({ role }) && keepCat) {
            lo = Math.min(lo, byRows ? range.r1 : range.c1)
            hi = Math.max(hi, byRows ? range.r2 : range.c2)
            if (first !== null && fromOf(range) !== first)
                return null
            first = fromOf(range)
            continue
        }
        const line = lineOf(range)
        if (line === null)
            return null
        if (role === "c:tx") {
            if (fromOf(range) !== toOf(range) || (header !== null && header !== fromOf(range)))
                return null
            header = fromOf(range)
        }
        else {
            if (first !== null && fromOf(range) !== first)
                return null
            first = fromOf(range)
        }
        if (isCat({ role })) {
            if (cat !== null && cat !== line)
                return null
            cat = line
        }
        lo = Math.min(lo, line)
        hi = Math.max(hi, line)
        for (let pos = fromOf(range); pos <= toOf(range); pos++)
            old.add(`${line},${pos}`)
        const own = lines.get(ser) ?? new Map<string, number>()
        own.set(role, line)
        lines.set(ser, own)
    }
    if (first === null)
        return null
    const ends = refs.filter((r) => r.role !== "c:tx").map((r) => toOf(r.range))
    const top = Math.min(first, header ?? first)
    const a = cellOf({ byRows }, lo, top)
    const b = cellOf({ byRows }, hi, Math.max(...ends))
    return { sheet, name, byRows, first, header, cat, lines, old,
        before: { c1: Math.min(a.col, b.col), r1: Math.min(a.row, b.row), c2: Math.max(a.col, b.col), r2: Math.max(a.row, b.row) } }
}

/**  a new chart element  */
const make = (doc: Document, name: string, val?: string): Element => {
    const el = doc.createElementNS(NS_C, name)
    if (val !== undefined)
        el.setAttribute("val", val)
    return el
}

/**  replace the points of a cache or literal by the given values (an
     empty point, null, has no `c:pt`; the point count covers it)  */
const setPoints = (doc: Document, data: Element, values: (string | number | null)[]): void => {
    for (const old of childrenOf(data, [ "c:ptCount", "c:pt" ]))
        data.removeChild(old)
    const anchor = childOf(data, [ "c:extLst" ])
    data.insertBefore(make(doc, "c:ptCount", String(values.length)), anchor)
    values.forEach((value, i) => {
        if (value === null)
            return
        const pt = make(doc, "c:pt")
        pt.setAttribute("idx", String(i))
        const v = make(doc, "c:v")
        v.textContent = String(value)
        pt.appendChild(v)
        data.insertBefore(pt, anchor)
    })
}

/**
 *  Write the values of a data source: its reference (or literal) of the
 *  fitting kind -- numbers stay numbers with their format code, text
 *  turns a number reference into a string one --, its cache and formula.
 *
 *  @param doc - the chart part DOM
 *  @param source - the data source element (`c:cat`, `c:val`, ...)
 *  @param values - the new values (null: an empty point)
 *  @param text - whether to write them as text
 *  @param formula - the new formula; undefined keeps the old one, null
 *                   writes a literal
 */
const writeSource = (doc: Document, source: Element, values: (string | number | null)[], text: boolean,
    formula: string | null | undefined): void => {
    const old = childOf(source, SOURCES)
    const f = formula === undefined ? (old === null ? null : childOf(old, [ "c:f" ])?.textContent ?? null) : formula
    const kind = f === null ? (text ? "c:strLit" : "c:numLit")
        : text ? (old?.nodeName === "c:multiLvlStrRef" ? "c:multiLvlStrRef" : "c:strRef") : "c:numRef"
    let ref = old
    if (old === null || old.nodeName !== kind) {
        ref = make(doc, kind)
        if (old !== null) {
            /*  the format code of numbers and the extensions carry over  */
            const format = childOf(childOf(old, [ "c:numCache" ]) ?? old, [ "c:formatCode" ])
            if (format !== null && !text)
                ref.appendChild(format.cloneNode(true))
            for (const ext of childrenOf(old, [ "c:extLst" ]))
                ref.appendChild(ext)
            source.replaceChild(ref, old)
        }
        else
            source.appendChild(ref)
    }
    ref = ref as Element
    if (kind.endsWith("Lit")) {
        if (kind === "c:numLit" && childOf(ref, [ "c:formatCode" ]) === null)
            ref.insertBefore(make(doc, "c:formatCode"), ref.firstChild).textContent = "General"
        setPoints(doc, ref, values)
        return
    }
    let fEl = childOf(ref, [ "c:f" ])
    if (fEl === null) {
        fEl = make(doc, "c:f")
        ref.insertBefore(fEl, ref.firstChild)
    }
    fEl.textContent = f
    const cacheName = kind === "c:numRef" ? "c:numCache" : kind === "c:strRef" ? "c:strCache" : "c:multiLvlStrCache"
    let cache = childOf(ref, [ cacheName ])
    if (cache === null) {
        cache = make(doc, cacheName)
        const format = childOf(ref, [ "c:formatCode" ])
        if (cacheName === "c:numCache") {
            const code = format ?? make(doc, "c:formatCode")
            if (format === null)
                code.textContent = "General"
            cache.appendChild(code)
        }
        else if (format !== null)
            ref.removeChild(format)
        ref.insertBefore(cache, childOf(ref, [ "c:extLst" ]))
    }
    if (cacheName === "c:multiLvlStrCache") {
        /*  a single level (pptc's generator writes its categories so)  */
        const levels = childrenOf(cache, [ "c:lvl" ])
        if (levels.length > 1)
            throw new PptcError("E_SCHEMA", "a chart with multi-level categories keeps them -- leave out 'categories'")
        for (const ptCount of childrenOf(cache, [ "c:ptCount" ]))
            cache.removeChild(ptCount)
        cache.insertBefore(make(doc, "c:ptCount", String(values.length)), cache.firstChild)
        const level = levels[0] ?? cache.appendChild(make(doc, "c:lvl")) as Element
        for (const pt of childrenOf(level, [ "c:pt" ]))
            level.removeChild(pt)
        const anchor = childOf(level, [ "c:extLst" ])
        values.forEach((value, i) => {
            if (value === null)
                return
            const pt = make(doc, "c:pt")
            pt.setAttribute("idx", String(i))
            pt.appendChild(make(doc, "c:v")).textContent = String(value)
            level.insertBefore(pt, anchor)
        })
        return
    }
    setPoints(doc, cache, values)
}

/**  write the name of a series: its cache (and formula), or its literal  */
const writeName = (doc: Document, ser: Element, name: string, formula: string | null | undefined): void => {
    let tx = childOf(ser, [ "c:tx" ])
    if (tx === null) {
        tx = make(doc, "c:tx")
        ser.insertBefore(tx, childOf(ser, [ "c:order" ])?.nextSibling ?? null)
    }
    const ref = childOf(tx, [ "c:strRef" ])
    const f = formula === undefined ? (ref === null ? null : childOf(ref, [ "c:f" ])?.textContent ?? null) : formula
    for (const old of childrenOf(tx, [ "c:strRef", "c:v" ]))
        if (f === null || old.nodeName === "c:v")
            tx.removeChild(old)
    if (f === null) {
        tx.appendChild(make(doc, "c:v")).textContent = name
        return
    }
    writeSource(doc, tx, [ name ], true, f)
}

/**  the data source element of a series, created in schema order  */
const sourceOf = (doc: Document, ser: Element, role: DataRole): Element => {
    const found = childOf(ser, [ role ])
    if (found !== null)
        return found
    const el = make(doc, role)
    ser.insertBefore(el, childOf(ser, FOLLOWERS[role]))
    return el
}

/**  the colour following a series colour: the next accent of a theme
     accent, the next colour of pptc's default cycle, else the theme
     accent PowerPoint's automatic colour gives the series' index  */
const nextColor = (color: Element, idx: number): { tag: string, val: string } | null => {
    const val = color.getAttribute("val") ?? ""
    if (color.nodeName === "a:schemeClr") {
        const m = /^accent([1-6])$/.exec(val)
        return m === null ? null : { tag: "a:schemeClr", val: `accent${Number(m[1]) % 6 + 1}` }
    }
    const i = DEFAULT_COLORS.indexOf(val.toUpperCase())
    return i >= 0 ? { tag: "a:srgbClr", val: DEFAULT_COLORS[(i + 1) % DEFAULT_COLORS.length] as string }
        : { tag: "a:schemeClr", val: `accent${idx % 6 + 1}` }
}

/**  give a cloned series the next colour: every occurrence of the
     series colour in its shape and marker properties (none: PowerPoint's
     automatic colour stays)  */
const recolor = (doc: Document, ser: Element, idx: number): void => {
    const scopes = [ childOf(ser, [ "c:spPr" ]), childOf(childOf(ser, [ "c:marker" ]), [ "c:spPr" ]) ]
        .filter((s): s is Element => s !== null)
    const colors = scopes.flatMap((s) => [ ...elements(s, "a:srgbClr"), ...elements(s, "a:schemeClr") ])
    const base = colors[0]
    const next = base === undefined ? null : nextColor(base, idx)
    if (base === undefined || next === null)
        return
    for (const color of colors.filter((c) => c.nodeName === base.nodeName && c.getAttribute("val") === base.getAttribute("val"))) {
        const el = doc.createElementNS(color.namespaceURI, next.tag)
        el.setAttribute("val", next.val)
        while (color.firstChild !== null)
            el.appendChild(color.firstChild)
        color.parentNode?.replaceChild(el, color)
    }
}

/**  clone the last series as a new one: its format, a fresh index, order
     and unique id, the next colour; per-point overrides of a series
     coloured as a whole, single labels, trendlines and error bars stay
     with the original  */
const cloneSeries = (doc: Document, last: Element, idx: number, order: number): Element => {
    const clone = last.cloneNode(true) as Element
    childOf(clone, [ "c:idx" ])?.setAttribute("val", String(idx))
    childOf(clone, [ "c:order" ])?.setAttribute("val", String(order))
    const varied = VARIED.includes((last.parentNode as Element).nodeName)
    for (const el of childrenOf(clone, [ "c:trendline", "c:errBars", ...varied ? [] : [ "c:dPt" ] ]))
        clone.removeChild(el)
    for (const label of childrenOf(childOf(clone, [ "c:dLbls" ]), [ "c:dLbl" ]))
        label.parentNode?.removeChild(label)
    if (!varied)
        recolor(doc, clone, idx)
    const ids = elements(doc, "c16:uniqueId").map((u) => parseInt((u.getAttribute("val") ?? "").slice(1, 9), 16))
        .filter(Number.isFinite)
    for (const unique of elements(clone, "c16:uniqueId")) {
        const val = unique.getAttribute("val") ?? ""
        const n = Math.max(-1, ...ids) + 1
        ids.push(n)
        unique.setAttribute("val", `{${n.toString(16).toUpperCase().padStart(8, "0")}${val.slice(9)}`)
    }
    last.parentNode?.insertBefore(clone, last.nextSibling)
    return clone
}

/**  drop what addresses a point beyond the new point count: per-point
     formats and labels  */
const dropPoints = (ser: Element, count: number): void => {
    const beyond = (el: Element): boolean => valOf(el, "c:idx") >= count
    for (const dPt of childrenOf(ser, [ "c:dPt" ]).filter(beyond))
        ser.removeChild(dPt)
    const labels = childOf(ser, [ "c:dLbls" ])
    for (const label of childrenOf(labels, [ "c:dLbl" ]).filter(beyond))
        labels?.removeChild(label)
}

/**  what el.set `data` did to a chart  */
export interface ChartDataDone {
    /**  the slide's relationship id of the chart  */
    relId: string
    /**  why the embedded workbook keeps its old data, null when it
         follows (or the chart has none)  */
    warning: string | null
}

/**
 *  Set the data of an existing chart in place.
 *
 *  @param pkg - the deck package
 *  @param slidePart - the slide part
 *  @param rels - the slide's relationships
 *  @param shape - the chart's graphic frame
 *  @param data - the new data (checked by the planner against the chart)
 *  @returns the chart's relationship id and a workbook warning
 *  @throws PptcError E_ADDR_NOTFOUND when the chart part is missing
 */
export const setChartData = async (pkg: Package, slidePart: string, rels: Document, shape: Element,
    data: ChartDataPatch): Promise<ChartDataDone> => {
    const name = firstElement(shape, "p:cNvPr")?.getAttribute("name") ?? ""
    const chartEl = firstElement(shape, "c:chart")
    const relId = chartEl?.getAttributeNS(NS_R, "id") ?? ""
    const part = pkg.targets(slidePart, rels).find((t) => t.id === relId)?.target ?? null
    if (part === null || !pkg.has(part))
        throw new PptcError("E_ADDR_NOTFOUND", `slide ${slidePart}: chart '${name}' has no chart part`)
    const doc = await pkg.xml(part)
    const series = seriesOf(doc)
    const last = series.at(-1)
    if (last === undefined)
        throw new PptcError("E_SCHEMA", `chart '${name}' has no series to take the format from`)
    if (data.categories !== undefined && series.some(multiLevel))
        throw new PptcError("E_SCHEMA", `chart '${name}' has multi-level categories -- leave out 'categories' to keep them`)
    const layout = analyze(series, data.categories === undefined)

    /*  as many series as the data gives: the trailing ones go, new ones
        are cloned from the last one (each from the one before)  */
    for (const ser of series.slice(data.series.length))
        ser.parentNode?.removeChild(ser)
    const kept = series.slice(0, data.series.length)
    const all = [ ...kept ]
    let next = layout === null ? 0 : Math.max(...[ ...layout.lines.values() ].flatMap((m) => [ ...m.values() ])) + 1
    const shared = new Map<string, number>()
    if (layout !== null)
        for (const role of [ "c:cat", "c:xVal" ]) {
            const used = [ ...new Set(series.map((s) => layout.lines.get(s)?.get(role))) ]
            if (used.length === 1 && used[0] !== undefined)
                shared.set(role, used[0])
        }
    const idxs = elements(doc, "c:ser").map((s) => valOf(s, "c:idx"))
    const orders = elements(doc, "c:ser").map((s) => valOf(s, "c:order"))
    for (let i = kept.length; i < data.series.length; i++) {
        const from = all.at(-1) as Element
        const clone = cloneSeries(doc, from, Math.max(-1, ...idxs) + 1, Math.max(-1, ...orders) + 1)
        idxs.push(valOf(clone, "c:idx"))
        orders.push(valOf(clone, "c:order"))
        all.push(clone)
        const model = layout?.lines.get(from)
        if (layout !== null && model !== undefined) {
            /*  the clone's own data sources on the next free lines, its
                name above its first one  */
            const lines = new Map<string, number>()
            for (const role of rolesOf(clone)) {
                const line = shared.get(role) ?? (model.has(role) ? next++ : undefined)
                if (line !== undefined)
                    lines.set(role, line)
            }
            const own = rolesOf(clone).find((r) => !shared.has(r) && lines.has(r))
            if (model.has("c:tx") && own !== undefined)
                lines.set("c:tx", lines.get(own) as number)
            layout.lines.set(clone, lines)
        }
    }

    /*  names, data sources and formulas, series by series  */
    const count = data.series[0]?.values?.length ?? data.series[0]?.x?.length ?? 0
    const writes: SheetEdit["writes"] = []
    const gaps: SheetEdit["clear"] = []
    const end = layout === null ? 0 : layout.first + count - 1
    all.forEach((ser, i) => {
        const s = data.series[i] as ChartDataPatch["series"][number]
        const lines = layout?.lines.get(ser)
        const cloned = i >= kept.length
        /*  a formula: the new range on the layout, the old one where the
            chart has no layout (a clone: a literal)  */
        const formulaFor = (role: string, from: number, to: number): string | null | undefined => {
            const line = lines?.get(role)
            if (layout !== null && line !== undefined)
                return rangeRef(layout, line, from, to)
            return cloned ? null : undefined
        }
        const txLine = lines?.get("c:tx")
        const header = layout !== null && txLine !== undefined && layout.header !== null
            ? cellOf(layout, txLine, layout.header) : null
        /*  a name in a header cell is never blank (the workbook's table
            names its columns by them): an empty one is "Series N"  */
        let name = s.name
        for (let n = i + 1; header !== null && name.trim() === ""; n++)
            if (!data.series.some((other) => other.name === `Series ${n}`))
                name = `Series ${n}`
        writeName(doc, ser, name, formulaFor("c:tx", layout?.header ?? 0, layout?.header ?? 0))
        if (header !== null)
            writes.push({ ...header, value: name })
        const sources: [ DataRole, (string | number | null)[] | undefined ][] = [
            [ "c:cat", data.categories ], [ "c:val", s.values ], [ "c:xVal", s.x ], [ "c:yVal", s.y ], [ "c:bubbleSize", s.size ] ]
        for (const [ role, values ] of sources) {
            if (values === undefined || !rolesOf(ser).includes(role))
                continue
            const source = sourceOf(doc, ser, role)
            const old = childOf(source, SOURCES)
            const text = role === "c:cat" && (values.some((v) => typeof v === "string") || (old !== null && !old.nodeName.startsWith("c:num")))
            writeSource(doc, source, values, text, formulaFor(role, layout?.first ?? 0, end))
            const line = lines?.get(role)
            if (layout !== null && line !== undefined)
                values.forEach((value, k) => {
                    /*  an empty point empties its cell  */
                    if (value === null)
                        gaps.push(cellOf(layout, line, layout.first + k))
                    else
                        writes.push({ ...cellOf(layout, line, layout.first + k), value })
                })
        }
        /*  kept categories: as many points as before  */
        dropPoints(ser, count)
    })

    /*  a series given a type or an axis moves there  */
    if (data.series.some((s) => s.type !== undefined || s.axis !== undefined))
        placeSeries(doc, all, all.map((ser, i) => {
            const s = data.series[i]
            const now = placementOf(ser)
            return now === null || s === undefined || (s.type === undefined && s.axis === undefined) ? null
                : { type: s.type ?? now.type, axis: s.axis ?? now.axis }
        }))

    /*  legend entries of series or points that are gone  */
    const varied = all.length === 1 && VARIED.includes((all[0]?.parentNode as Element | undefined)?.nodeName ?? "")
    for (const entry of elements(doc, "c:legendEntry"))
        if (valOf(entry, "c:idx") >= (varied ? count : all.length))
            entry.parentNode?.removeChild(entry)
    pkg.write(part, doc)

    /*  the embedded workbook follows  */
    const external = firstElement(doc, "c:externalData")
    if (external === null)
        return { relId, warning: null }
    const chartRels = pkg.targets(part, await pkg.rels(part))
    const book = chartRels.find((r) => r.id === (external.getAttributeNS(NS_R, "id") ?? ""))
    const keep = (why: string): ChartDataDone =>
        ({ relId, warning: `chart '${name}': the chart shows the new data, but its workbook ${why} and keeps the old `
            + "data -- PowerPoint's 'Edit Data' would bring it back; rebuild the chart (el.rm + el.add) to keep both in step" })
    if (book === undefined)
        return { relId, warning: null }
    if (book.target === null)
        return keep("is linked from another file")
    if (layout === null)
        return keep("does not hold the data as one table pptc can rewrite")
    if (!pkg.has(book.target))
        return { relId, warning: null }
    /*  the new data block: from the old block's first line (the
        categories) to the last series line  */
    const lines = all.flatMap((ser) => [ ...layout.lines.get(ser)?.values() ?? [] ])
    const a = cellOf(layout, Math.min(layout.byRows ? layout.before.r1 : layout.before.c1, ...lines),
        Math.min(layout.first, layout.header ?? layout.first))
    const b = cellOf(layout, Math.max(...lines), Math.max(end, layout.header ?? end))
    const fresh = new Set(writes.map((w) => `${w.col},${w.row}`))
    const clear = [ ...layout.old ].map((key) => {
        const [ line, pos ] = key.split(",").map(Number) as [ number, number ]
        return cellOf(layout, line, pos)
    }).filter((c) => !fresh.has(`${c.col},${c.row}`)).concat(gaps)
    try {
        const bytes = await bytesOf(pkg.zip, book.target) as Buffer
        pkg.write(book.target, await editWorkbook(bytes, { sheet: layout.name, writes, clear, before: layout.before,
            after: { c1: Math.min(a.col, b.col), r1: Math.min(a.row, b.row), c2: Math.max(a.col, b.col), r2: Math.max(a.row, b.row) } }))
    }
    catch (err) {
        return keep(err instanceof Error ? err.message : "cannot be read")
    }
    return { relId, warning: null }
}
