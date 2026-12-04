/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/chart-groups: the series of a chart on its chart groups and
**  value axes -- the type each series is plotted as and the axis it is
**  plotted against, read (`state`) and set in place: a combination chart
**  of el.add (generated as a chart of one type, then regrouped) and el.set
**  `data` with a series `type` or `axis`. A series moves into the group of
**  its type and axis (created as PowerPoint writes it), keeping its index,
**  order, name, data, labels and colour; the secondary axes come with the
**  first series on them and go with the last.
*/

import type { Document, Element } from "@xmldom/xmldom"
import { childOf, childrenOf, elements, firstElement } from "./xml.js"

/**  the DrawingML chart namespace  */
const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"

/**  the DrawingML main namespace  */
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"

/**  a series type a combination takes  */
export type SeriesKind = "column" | "columnStacked" | "line" | "area" | "areaStacked"

/**  where a series is plotted: its type and value axis  */
export interface SeriesPlacement {
    type: SeriesKind
    axis: "primary" | "secondary"
}

/**  a value axis of el.add (`axes.y2`): title, range, number format  */
export interface AxisOptions {
    title?: string | undefined
    min?: number | undefined
    max?: number | undefined
    format?: string | undefined
}

/**  the chart group elements a combination uses, by series type  */
const GROUP_OF: Record<SeriesKind, { tag: string, grouping: string }> = {
    column: { tag: "c:barChart", grouping: "clustered" },
    columnStacked: { tag: "c:barChart", grouping: "stacked" },
    line: { tag: "c:lineChart", grouping: "standard" },
    area: { tag: "c:areaChart", grouping: "standard" },
    areaStacked: { tag: "c:areaChart", grouping: "stacked" }
}

/**  the drawing order of the group kinds: areas behind columns behind
     lines  */
const RANK: Record<string, number> = { "c:areaChart": 0, "c:barChart": 1, "c:lineChart": 2 }

/**  the axis elements of a plot area  */
const AXES = [ "c:valAx", "c:catAx", "c:dateAx", "c:serAx" ]

/**  the chart group elements of a plot area  */
const GROUPS = [ "c:barChart", "c:bar3DChart", "c:lineChart", "c:line3DChart", "c:pieChart", "c:pie3DChart", "c:ofPieChart",
    "c:doughnutChart", "c:areaChart", "c:area3DChart", "c:radarChart", "c:scatterChart", "c:bubbleChart", "c:stockChart",
    "c:surfaceChart", "c:surface3DChart" ]

/**  the children of a series in schema order, per group kind  */
const SERIES_ORDER: Record<string, string[]> = {
    "c:barChart": [ "c:idx", "c:order", "c:tx", "c:spPr", "c:invertIfNegative", "c:pictureOptions", "c:dPt", "c:dLbls", "c:trendline",
        "c:errBars", "c:cat", "c:val", "c:shape", "c:extLst" ],
    "c:lineChart": [ "c:idx", "c:order", "c:tx", "c:spPr", "c:marker", "c:dPt", "c:dLbls", "c:trendline", "c:errBars", "c:cat", "c:val",
        "c:smooth", "c:extLst" ],
    "c:areaChart": [ "c:idx", "c:order", "c:tx", "c:spPr", "c:pictureOptions", "c:dPt", "c:dLbls", "c:trendline", "c:errBars", "c:cat",
        "c:val", "c:extLst" ]
}

/**  the children of a series every kind takes as they are  */
const KEPT = [ "c:idx", "c:order", "c:tx", "c:dLbls", "c:trendline", "c:errBars", "c:cat", "c:val", "c:extLst" ]

/**  the data label positions each group kind allows (bar: clustered,
     stacked)  */
const LABEL_POSITIONS: Record<string, string[]> = {
    clustered: [ "ctr", "inEnd", "inBase", "outEnd" ],
    stacked: [ "ctr", "inEnd", "inBase" ],
    "c:lineChart": [ "ctr", "l", "r", "t", "b" ],
    "c:areaChart": []
}

/**  a new chart element with an optional `val`  */
const make = (doc: Document, name: string, val?: string): Element => {
    const el = doc.createElementNS(name.startsWith("a:") ? NS_A : NS_C, name)
    if (val !== undefined)
        el.setAttribute("val", val)
    return el
}

/**  the `val` of a direct child, null when absent  */
const valOf = (parent: Element | null, name: string): string | null =>
    childOf(parent, [ name ])?.getAttribute("val") ?? null

/**  the plot area of a chart part  */
const plotAreaOf = (doc: Document): Element | null => firstElement(doc, "c:plotArea")

/**  the chart groups of a plot area  */
const groupsOf = (plotArea: Element | null): Element[] => childrenOf(plotArea, GROUPS)

/**  the id of the primary value axis: the plot area's first value axis  */
const primaryValAxis = (plotArea: Element | null): string | null =>
    valOf(childOf(plotArea, [ "c:valAx" ]), "c:axId")

/**  the axis ids a group plots against  */
const axIdsOf = (group: Element): string[] => childrenOf(group, [ "c:axId" ]).map((a) => a.getAttribute("val") ?? "")

/**  whether a group plots against the secondary value axis: none of its
     axes is the primary value axis  */
const onSecondary = (group: Element, primary: string | null): boolean =>
    primary !== null && !axIdsOf(group).includes(primary)

/**
 *  The series type of a chart group as a combination names it, null for
 *  a group that combines with no other (a horizontal bar, pie, scatter,
 *  ...).
 *
 *  @param group - the chart group element
 *  @returns the series type
 */
export const kindOfGroup = (group: Element): SeriesKind | null => {
    const grouping = valOf(group, "c:grouping")
    if (group.nodeName === "c:barChart")
        return valOf(group, "c:barDir") === "bar" ? null : grouping === "stacked" ? "columnStacked" : "column"
    if (group.nodeName === "c:lineChart")
        return "line"
    if (group.nodeName === "c:areaChart")
        return grouping === "stacked" ? "areaStacked" : "area"
    return null
}

/**
 *  Whether a series is plotted against the secondary value axis.
 *
 *  @param ser - the `c:ser` element
 *  @returns true on the secondary axis
 */
export const seriesOnSecondary = (ser: Element): boolean => {
    const group = ser.parentNode as Element | null
    const plotArea = group?.parentNode as Element | null
    return group !== null && onSecondary(group, primaryValAxis(plotArea ?? null))
}

/**  the colour element of a series' format: the fill of a column or
     area, the line of a line, null when its colour is automatic  */
const seriesColor = (ser: Element): Element | null => {
    const spPr = childOf(ser, [ "c:spPr" ])
    const fill = childOf(childOf(spPr, [ "a:solidFill" ]), [ "a:srgbClr", "a:schemeClr", "a:sysClr", "a:prstClr" ])
    const line = childOf(childOf(childOf(spPr, [ "a:ln" ]), [ "a:solidFill" ]), [ "a:srgbClr", "a:schemeClr", "a:sysClr", "a:prstClr" ])
    return (ser.parentNode as Element | null)?.nodeName === "c:lineChart" ? line ?? fill : fill ?? line
}

/**  a solid fill of a colour  */
const solidFill = (doc: Document, color: Element): Element => {
    const fill = make(doc, "a:solidFill")
    fill.appendChild(color.cloneNode(true))
    return fill
}

/**  the outline of a line series (as PptxGenJS draws pptc's lines)  */
const lineOf = (doc: Document, color: Element | null, width: string): Element => {
    const ln = make(doc, "a:ln")
    ln.setAttribute("w", width)
    ln.setAttribute("cap", "flat")
    if (color !== null)
        ln.appendChild(solidFill(doc, color))
    ln.appendChild(make(doc, "a:prstDash", "solid"))
    ln.appendChild(make(doc, "a:round"))
    return ln
}

/**  drop the data label positions a group kind does not allow  */
const sanitizeLabels = (scope: Element, tag: string, grouping: string): void => {
    const allowed = LABEL_POSITIONS[tag === "c:barChart" ? grouping : tag] ?? []
    for (const pos of elements(scope, "c:dLblPos"))
        if (!allowed.includes(pos.getAttribute("val") ?? ""))
            pos.parentNode?.removeChild(pos)
}

/**  whether the line series of a plot area show markers: one of them
     has a marker symbol other than none (a line without `c:marker`
     takes PowerPoint's automatic one)  */
const linesMarked = (plotArea: Element): boolean =>
    childrenOf(plotArea, [ "c:lineChart" ]).flatMap((g) => childrenOf(g, [ "c:ser" ]))
        .some((ser) => valOf(childOf(ser, [ "c:marker" ]), "c:symbol") !== "none")

/**  a series rebuilt for another group kind: what every kind takes kept,
     the format of the new kind in the series' colour; a line with
     circle markers (`markers`) or none  */
const convertSeries = (doc: Document, ser: Element, tag: string, grouping: string, smooth: boolean, markers: boolean): Element => {
    const color = seriesColor(ser)
    const out = make(doc, "c:ser")
    const parts = new Map<string, Element[]>()
    for (const child of childrenOf(ser).filter((c) => KEPT.includes(c.nodeName)))
        parts.set(child.nodeName, [ ...parts.get(child.nodeName) ?? [], child ])
    /*  one error bar set on columns and lines  */
    if (tag !== "c:areaChart" && (parts.get("c:errBars")?.length ?? 0) > 1)
        parts.set("c:errBars", (parts.get("c:errBars") ?? []).slice(0, 1))
    const spPr = make(doc, "c:spPr")
    if (tag === "c:lineChart")
        spPr.appendChild(lineOf(doc, color, "25400"))
    else if (color !== null)
        spPr.appendChild(solidFill(doc, color))
    parts.set("c:spPr", [ spPr ])
    if (tag === "c:barChart")
        parts.set("c:invertIfNegative", [ make(doc, "c:invertIfNegative", "0") ])
    if (tag === "c:lineChart") {
        const marker = make(doc, "c:marker")
        marker.appendChild(make(doc, "c:symbol", markers ? "circle" : "none"))
        if (markers) {
            marker.appendChild(make(doc, "c:size", "6"))
            const markerPr = make(doc, "c:spPr")
            if (color !== null)
                markerPr.appendChild(solidFill(doc, color))
            markerPr.appendChild(lineOf(doc, color, "9525"))
            marker.appendChild(markerPr)
        }
        parts.set("c:marker", [ marker ])
        parts.set("c:smooth", [ make(doc, "c:smooth", smooth ? "1" : "0") ])
    }
    for (const name of SERIES_ORDER[tag] ?? [])
        for (const child of parts.get(name) ?? [])
            out.appendChild(child)
    sanitizeLabels(out, tag, grouping)
    return out
}

/**  the elements of a chart group following its series (schema order)  */
const AFTER_SERIES = [ "c:dLbls", "c:gapWidth", "c:overlap", "c:serLines", "c:dropLines", "c:hiLowLines", "c:upDownBars", "c:marker",
    "c:smooth", "c:axId", "c:extLst" ]

/**  put a series into a group by its plot order  */
const insertSeries = (group: Element, ser: Element): void => {
    const order = Number(valOf(ser, "c:order") ?? "0")
    const before = childrenOf(group, [ "c:ser" ]).find((s) => Number(valOf(s, "c:order") ?? "0") > order)
        ?? childrenOf(group).find((c) => AFTER_SERIES.includes(c.nodeName)) ?? null
    group.insertBefore(ser, before)
}

/**  a new chart group of a series type on the given axes, its data
     labels those of the group the first series comes from  */
const newGroup = (doc: Document, kind: SeriesKind, axes: [ string, string ], labels: Element | null): Element => {
    const { tag, grouping } = GROUP_OF[kind]
    const group = make(doc, tag)
    if (tag === "c:barChart")
        group.appendChild(make(doc, "c:barDir", "col"))
    group.appendChild(make(doc, "c:grouping", grouping))
    group.appendChild(make(doc, "c:varyColors", "0"))
    if (labels !== null) {
        const copy = labels.cloneNode(true) as Element
        sanitizeLabels(copy, tag, grouping)
        group.appendChild(copy)
    }
    if (tag === "c:barChart") {
        group.appendChild(make(doc, "c:gapWidth", "150"))
        if (grouping === "stacked")
            group.appendChild(make(doc, "c:overlap", "100"))
    }
    if (tag === "c:lineChart")
        group.appendChild(make(doc, "c:marker", "1"))
    for (const id of axes)
        group.appendChild(make(doc, "c:axId", id))
    return group
}

/**  the title of a value axis (as PowerPoint writes an axis title)  */
const axisTitle = (doc: Document, text: string): Element => {
    const title = make(doc, "c:title")
    const tx = make(doc, "c:tx")
    const rich = make(doc, "c:rich")
    const bodyPr = make(doc, "a:bodyPr")
    bodyPr.setAttribute("rot", "-5400000")
    bodyPr.setAttribute("vert", "horz")
    rich.appendChild(bodyPr)
    rich.appendChild(make(doc, "a:lstStyle"))
    const p = make(doc, "a:p")
    const pPr = make(doc, "a:pPr")
    pPr.appendChild(make(doc, "a:defRPr"))
    p.appendChild(pPr)
    const r = make(doc, "a:r")
    const t = make(doc, "a:t")
    t.appendChild(doc.createTextNode(text))
    r.appendChild(t)
    p.appendChild(r)
    rich.appendChild(p)
    tx.appendChild(rich)
    title.appendChild(tx)
    title.appendChild(make(doc, "c:overlay", "0"))
    return title
}

/**  replace a direct child of a value axis (or put it in schema order)  */
const setAxisChild = (axis: Element, child: Element, before: string[]): void => {
    const old = childOf(axis, [ child.nodeName ])
    if (old !== null) {
        axis.replaceChild(child, old)
        return
    }
    axis.insertBefore(child, childrenOf(axis).find((c) => before.includes(c.nodeName)) ?? null)
}

/**  the children of a value axis after its title (schema order)  */
const AFTER_TITLE = [ "c:numFmt", "c:majorTickMark", "c:minorTickMark", "c:tickLblPos", "c:spPr", "c:txPr", "c:crossAx", "c:crosses",
    "c:crossesAt", "c:crossBetween", "c:majorUnit", "c:minorUnit", "c:dispUnits", "c:extLst" ]

/**  the range, number format and title of a value axis  */
const formatValAxis = (doc: Document, axis: Element, options: AxisOptions): void => {
    const scaling = childOf(axis, [ "c:scaling" ])
    for (const old of childrenOf(scaling, [ "c:max", "c:min" ]))
        scaling?.removeChild(old)
    const ext = childOf(scaling, [ "c:extLst" ])
    if (options.max !== undefined)
        scaling?.insertBefore(make(doc, "c:max", String(options.max)), ext)
    if (options.min !== undefined)
        scaling?.insertBefore(make(doc, "c:min", String(options.min)), ext)
    const numFmt = make(doc, "c:numFmt")
    numFmt.setAttribute("formatCode", options.format ?? "General")
    numFmt.setAttribute("sourceLinked", options.format !== undefined ? "0" : "1")
    setAxisChild(axis, numFmt, AFTER_TITLE.slice(1))
    const old = childOf(axis, [ "c:title" ])
    if (old !== null)
        axis.removeChild(old)
    if (options.title !== undefined)
        setAxisChild(axis, axisTitle(doc, options.title), AFTER_TITLE)
}

/**  the secondary axes of a plot area: created from the primary ones as
     PowerPoint writes them (the value axis on the right, crossing at the
     maximum, without gridlines; the category axis hidden) when missing  */
const secondaryAxes = (doc: Document, plotArea: Element, primary: string): [ string, string ] => {
    for (const group of groupsOf(plotArea))
        if (onSecondary(group, primary) && axIdsOf(group).length >= 2)
            return [ axIdsOf(group)[0] as string, axIdsOf(group)[1] as string ]
    const axes = childrenOf(plotArea, AXES)
    const valAx = axes.find((a) => a.nodeName === "c:valAx" && valOf(a, "c:axId") === primary) ?? null
    const catAx = axes.find((a) => a.nodeName !== "c:valAx" && valOf(a, "c:crossAx") === primary)
        ?? axes.find((a) => a.nodeName === "c:catAx") ?? null
    const top = Math.max(0, ...elements(plotArea, "c:axId").map((a) => Number(a.getAttribute("val") ?? "0")).filter(Number.isFinite))
    const valId = String(top + 1)
    const catId = String(top + 2)
    const val = valAx === null ? make(doc, "c:valAx") : valAx.cloneNode(true) as Element
    const cat = catAx === null ? make(doc, "c:catAx") : catAx.cloneNode(true) as Element
    for (const [ axis, id, cross, pos ] of [ [ val, valId, catId, "r" ], [ cat, catId, valId, "b" ] ] as const) {
        childOf(axis, [ "c:axId" ])?.setAttribute("val", id)
        childOf(axis, [ "c:crossAx" ])?.setAttribute("val", cross)
        childOf(axis, [ "c:axPos" ])?.setAttribute("val", pos)
        for (const drop of childrenOf(axis, [ "c:majorGridlines", "c:minorGridlines", "c:title" ]))
            axis.removeChild(drop)
    }
    for (const [ axis, hidden ] of [ [ cat, "1" ], [ val, "0" ] ] as const) {
        const del = childOf(axis, [ "c:delete" ])
        if (del !== null)
            del.setAttribute("val", hidden)
        else
            axis.insertBefore(make(doc, "c:delete", hidden), childOf(axis, [ "c:axPos" ]))
    }
    /*  its own scale: no range, the source's number format  */
    formatValAxis(doc, val, {})
    const crosses = make(doc, "c:crosses", "max")
    const old = childOf(val, [ "c:crosses", "c:crossesAt" ])
    if (old !== null)
        val.replaceChild(crosses, old)
    const last = axes.at(-1) ?? null
    plotArea.insertBefore(val, last?.nextSibling ?? null)
    plotArea.insertBefore(cat, val.nextSibling)
    return [ catId, valId ]
}

/**
 *  Read where a series is plotted: its type and value axis.
 *
 *  @param ser - the `c:ser` element
 *  @returns the placement, null when its group combines with no other
 */
export const placementOf = (ser: Element): SeriesPlacement | null => {
    const group = ser.parentNode as Element | null
    const kind = group === null ? null : kindOfGroup(group)
    return kind === null ? null : { type: kind, axis: seriesOnSecondary(ser) ? "secondary" : "primary" }
}

/**
 *  Plot the series of a chart part as given: each series that is not yet
 *  where its placement says moves into the group of its type and axis
 *  (created when missing, the secondary axes with it), emptied groups
 *  and unused axes go. A value axis of its own (el.add `axes.y2`) is
 *  formatted on the secondary axis.
 *
 *  @param doc - the chart part DOM (changed in place)
 *  @param series - the series in plot order
 *  @param placements - where each series goes (by plot order; null:
 *                      it stays)
 *  @param options - a line series' smoothing and markers (by default
 *                  those of the chart's lines as they were, none without
 *                  lines), the secondary axis' format
 *  @returns true when the part changed
 */
export const placeSeries = (doc: Document, series: Element[], placements: (SeriesPlacement | null)[],
    options: { smooth?: boolean | undefined, markers?: boolean | undefined, y2?: AxisOptions | undefined } = {}): boolean => {
    const plotArea = plotAreaOf(doc)
    const primary = primaryValAxis(plotArea)
    if (plotArea === null || primary === null)
        return false
    const markers = options.markers ?? linesMarked(plotArea)
    const primaryAxes = (): [ string, string ] => {
        const catAx = childrenOf(plotArea, AXES).find((a) => a.nodeName !== "c:valAx" && valOf(a, "c:crossAx") === primary)
        return [ valOf(catAx ?? null, "c:axId") ?? "", primary ]
    }
    let changed = false
    series.forEach((ser, i) => {
        const want = placements[i] ?? null
        const now = placementOf(ser)
        if (want === null || now === null || (now.type === want.type && now.axis === want.axis))
            return
        const from = ser.parentNode as Element
        const { tag, grouping } = GROUP_OF[want.type]
        let group = groupsOf(plotArea).find((g) => kindOfGroup(g) === want.type && onSecondary(g, primary) === (want.axis === "secondary"))
        if (group === undefined) {
            const axes = want.axis === "secondary" ? secondaryAxes(doc, plotArea, primary) : primaryAxes()
            group = newGroup(doc, want.type, axes, childOf(from, [ "c:dLbls" ]))
            const groups = groupsOf(plotArea)
            const after = groups.find((g) => (RANK[g.nodeName] ?? 1) > (RANK[tag] ?? 1)) ?? groups.at(-1)?.nextSibling ?? null
            plotArea.insertBefore(group, after)
        }
        const moved = from.nodeName === tag ? ser : convertSeries(doc, ser, tag, grouping, options.smooth === true, markers)
        if (moved === ser)
            sanitizeLabels(ser, tag, grouping)
        from.removeChild(ser)
        insertSeries(group, moved)
        series[i] = moved
        changed = true
    })
    if (!changed && options.y2 === undefined)
        return false

    /*  emptied groups and the axes no group plots against go  */
    for (const group of groupsOf(plotArea))
        if (childrenOf(group, [ "c:ser" ]).length === 0 && groupsOf(plotArea).length > 1)
            plotArea.removeChild(group)
    const used = new Set(groupsOf(plotArea).flatMap(axIdsOf))
    for (const axis of childrenOf(plotArea, AXES))
        if (!used.has(valOf(axis, "c:axId") ?? ""))
            plotArea.removeChild(axis)
    const y2 = options.y2
    const secondary = groupsOf(plotArea).find((g) => onSecondary(g, primary))
    if (y2 !== undefined && secondary !== undefined) {
        const id = axIdsOf(secondary).find((a) => childrenOf(plotArea, [ "c:valAx" ]).some((v) => valOf(v, "c:axId") === a))
        const axis = childrenOf(plotArea, [ "c:valAx" ]).find((v) => valOf(v, "c:axId") === id)
        if (axis !== undefined)
            formatValAxis(doc, axis, y2)
    }
    return true
}
