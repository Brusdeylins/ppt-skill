/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/chart: the data of a chart part as its caches hold it -- the
**  chart groups of the plot area, the series in plot order and their
**  names, categories and values. Shared by the reader (`state`) and the
**  in-place data update (el.set `data`).
*/

import type { Document, Element } from "@xmldom/xmldom"
import type { ChartInfo, ChartSeriesInfo } from "../core/model.js"
import { firstElement } from "./xml.js"

/**  the chart group elements of a plot area with their el.add type name
     (null: named by the bar direction and grouping)  */
const GROUPS: Record<string, string | null> = {
    "c:barChart": null, "c:bar3DChart": null, "c:lineChart": "line", "c:line3DChart": "line",
    "c:pieChart": "pie", "c:pie3DChart": "pie", "c:ofPieChart": "pie", "c:doughnutChart": "doughnut",
    "c:areaChart": "area", "c:area3DChart": "area", "c:radarChart": "radar", "c:scatterChart": "scatter",
    "c:bubbleChart": "bubble", "c:stockChart": "stock", "c:surfaceChart": "surface", "c:surface3DChart": "surface"
}

/**  the data source elements of a series: categories and values of a
     category chart, x, y and bubble sizes of a scatter or bubble chart  */
export type DataRole = "c:cat" | "c:val" | "c:xVal" | "c:yVal" | "c:bubbleSize"

/**
 *  The direct child elements of an element with one of the given names.
 *
 *  @param parent - the element (null: none)
 *  @param names - qualified names
 *  @returns the matching children in document order
 */
export const childrenOf = (parent: Element | null, names: string[]): Element[] => {
    const out: Element[] = []
    for (let n = parent?.firstChild ?? null; n !== null; n = n.nextSibling)
        if (n.nodeType === 1 && names.includes(n.nodeName))
            out.push(n as Element)
    return out
}

/**  the first direct child with one of the given names, null when none  */
export const childOf = (parent: Element | null, names: string[]): Element | null =>
    childrenOf(parent, names)[0] ?? null

/**  the integer `val` of a direct child (`c:idx`, `c:order`), -1 when absent  */
export const valOf = (parent: Element, name: string): number => {
    const v = Number(childOf(parent, [ name ])?.getAttribute("val") ?? "")
    return Number.isInteger(v) ? v : -1
}

/**
 *  The chart groups of a chart part's plot area.
 *
 *  @param doc - the chart part DOM
 *  @returns the group elements (`c:barChart`, `c:lineChart`, ...)
 */
export const chartGroups = (doc: Document): Element[] =>
    childrenOf(firstElement(doc, "c:plotArea"), Object.keys(GROUPS))

/**  whether a chart group plots x/y data (scatter, bubble)  */
export const isXyGroup = (group: Element): boolean =>
    group.nodeName === "c:scatterChart" || group.nodeName === "c:bubbleChart"

/**
 *  The series of a chart in plot order (`c:order`, document order on a
 *  tie), across the groups of a combination chart.
 *
 *  @param doc - the chart part DOM
 *  @returns the `c:ser` elements
 */
export const seriesOf = (doc: Document): Element[] =>
    chartGroups(doc).flatMap((g) => childrenOf(g, [ "c:ser" ]))
        .map((ser, i) => ({ ser, i, order: valOf(ser, "c:order") }))
        .sort((a, b) => a.order - b.order || a.i - b.i)
        .map((s) => s.ser)

/**  the el.add type name of a chart group  */
const groupType = (group: Element): string => {
    const name = GROUPS[group.nodeName]
    if (name === "area")
        return childOf(group, [ "c:grouping" ])?.getAttribute("val") === "stacked" ? "areaStacked" : "area"
    if (name !== null && name !== undefined)
        return name
    const base = childOf(group, [ "c:barDir" ])?.getAttribute("val") === "bar" ? "bar" : "column"
    return childOf(group, [ "c:grouping" ])?.getAttribute("val") === "stacked" ? `${base}Stacked` : base
}

/**  the cache (or literal) of a data source: its points by index  */
const sourceData = (source: Element | null): { strings: boolean, count: number, pts: Map<number, string> } | null => {
    const ref = childOf(source, [ "c:strRef", "c:numRef", "c:multiLvlStrRef", "c:strLit", "c:numLit" ])
    if (ref === null)
        return null
    const data = ref.nodeName.endsWith("Lit") ? ref
        : childOf(ref, [ "c:strCache", "c:numCache", "c:multiLvlStrCache" ])
    if (data === null)
        return null
    const strings = ref.nodeName !== "c:numRef" && ref.nodeName !== "c:numLit"
    /*  multi-level categories: the first level holds the leaf labels  */
    const level = data.nodeName === "c:multiLvlStrCache" ? childOf(data, [ "c:lvl" ]) : data
    const pts = new Map<number, string>()
    for (const pt of childrenOf(level, [ "c:pt" ]))
        pts.set(Number(pt.getAttribute("idx") ?? "-1"), childOf(pt, [ "c:v" ])?.textContent ?? "")
    const count = Number(childOf(data, [ "c:ptCount" ])?.getAttribute("val") ?? "")
    return { strings, count: Number.isInteger(count) && count >= 0 ? count : Math.max(-1, ...pts.keys()) + 1, pts }
}

/**  the numbers of a data source, null for an empty point  */
const numbers = (source: Element | null): (number | null)[] | undefined => {
    const data = sourceData(source)
    if (data === null)
        return undefined
    return Array.from({ length: data.count }, (_, i) => {
        const v = data.pts.get(i)
        const n = v === undefined || v.trim() === "" ? NaN : Number(v)
        return Number.isFinite(n) ? n : null
    })
}

/**
 *  The name of a series as cached (`c:tx`), "" when it has none.
 *
 *  @param ser - the `c:ser` element
 *  @returns the series name
 */
export const seriesName = (ser: Element): string => {
    const tx = childOf(ser, [ "c:tx" ])
    const literal = childOf(tx, [ "c:v" ])
    if (literal !== null)
        return literal.textContent ?? ""
    return sourceData(tx)?.pts.get(0) ?? ""
}

/**
 *  Whether a series' categories have several levels.
 *
 *  @param ser - the `c:ser` element
 *  @returns true for a multi-level category cache of two or more levels
 */
export const multiLevel = (ser: Element): boolean => {
    const cache = firstElement(childOf(ser, [ "c:cat" ]) ?? ser, "c:multiLvlStrCache")
    return cache !== null && childrenOf(cache, [ "c:lvl" ]).length > 1
}

/**
 *  Read the data of a chart part back: type, categories and series.
 *
 *  @param doc - the chart part DOM
 *  @returns the chart data, null when the part has no chart group
 */
export const readChart = (doc: Document): ChartInfo | null => {
    const groups = chartGroups(doc)
    if (groups.length === 0)
        return null
    const type = [ ...new Set(groups.map(groupType)) ].join("+")
    const series = seriesOf(doc)
    const out = { type } as ChartInfo
    const first = series.find((ser) => !isXyGroup(ser.parentNode as Element))
    if (first !== undefined) {
        const cat = sourceData(childOf(first, [ "c:cat" ]))
        if (cat !== null)
            out.categories = Array.from({ length: cat.count }, (_, i) => {
                const v = cat.pts.get(i) ?? ""
                return cat.strings || v.trim() === "" || !Number.isFinite(Number(v)) ? v : Number(v)
            })
        if (multiLevel(first))
            out.multiLevel = true
    }
    out.series = []
    for (const ser of series) {
        const info: ChartSeriesInfo = { name: seriesName(ser) }
        if (isXyGroup(ser.parentNode as Element)) {
            const x = numbers(childOf(ser, [ "c:xVal" ]))
            const y = numbers(childOf(ser, [ "c:yVal" ]))
            const size = numbers(childOf(ser, [ "c:bubbleSize" ]))
            Object.assign(info, x !== undefined && { x }, y !== undefined && { y }, size !== undefined && { size })
        }
        else {
            const values = numbers(childOf(ser, [ "c:val" ]))
            if (values !== undefined)
                info.values = values
        }
        out.series.push(info)
    }
    return out
}
