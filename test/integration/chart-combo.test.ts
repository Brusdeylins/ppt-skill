/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: combination charts -- el.add series of another type
**  (columns, lines, areas) and on the secondary value axis (`axes.y2`
**  formats it), written as PowerPoint writes them (one group per type and
**  axis, the secondary axes on the right with a hidden category axis);
**  el.set `data` moves a series of an existing or planned chart to
**  another type or axis in place and back; `state` reads each series'
**  type and axis in the form el.add takes them; plan-time errors.
*/

import { beforeEach, describe, expect, it } from "vitest"
import type { Element } from "@xmldom/xmldom"
import { childrenOf, elements, firstElement } from "../../src/engine/xml.js"
import { apply, chartOf, failure, freshDeck, stateOf } from "../util/elements.js"

let deck: string

/**  the chart data `state` reads back  */
const readBack = async (name: string): Promise<unknown> =>
    (await stateOf(deck)).slides.at(-1)?.shapes.find((s) => s.name.startsWith(`${name}-`))?.chart

/**  the chart groups of a chart part: tag, grouping, series names and
     axis ids  */
const groups = (root: Element): string[] =>
    childrenOf(firstElement(root, "c:plotArea")).filter((c) => c.nodeName.endsWith("Chart")).map((g) => [
        g.nodeName, firstElement(g, "c:grouping")?.getAttribute("val") ?? "-",
        childrenOf(g, [ "c:ser" ]).map((s) => firstElement(firstElement(s, "c:tx") as Element, "c:v")?.textContent ?? "").join(","),
        childrenOf(g, [ "c:axId" ]).map((a) => a.getAttribute("val")).join(",")
    ].join(" "))

/**  the axes of a chart part: tag, id, deleted, position, crossing axis  */
const axes = (root: Element): string[] =>
    childrenOf(firstElement(root, "c:plotArea"), [ "c:valAx", "c:catAx" ]).map((a) => [ a.nodeName,
        ...[ "c:axId", "c:delete", "c:axPos", "c:crossAx", "c:crosses" ].map((t) => childrenOf(a, [ t ])[0]?.getAttribute("val") ?? "-")
    ].join(" "))

/**  a column chart of two series  */
const COLUMNS = { type: "column", categories: [ "Q1", "Q2", "Q3" ],
    series: [ { name: "Revenue", values: [ 10, 20, 30 ] }, { name: "Margin", values: [ 0.1, 0.15, 0.2 ] } ] }

beforeEach(async () => {
    deck = await freshDeck("chart-combo.pptx")
    await apply(deck, [ { op: "slide.add", layout: "DEFAULT", ref: "c" } ])
})

describe("el.add combination charts", () => {
    it("plots a line series on the secondary axis, formatted by axes.y2", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "chart", name: "Combo", frame: { x: 1, y: 1, w: 7, h: 4 },
            data: { type: "column", categories: [ "Q1", "Q2", "Q3" ], legend: "bottom",
                series: [ { name: "Revenue", values: [ 10, 20, 30 ] },
                    { name: "Margin", values: [ 0.1, 0.15, 0.2 ], type: "line", axis: "secondary" } ],
                axes: { y: { title: "EUR" }, y2: { title: "Margin", min: 0, max: 0.5, format: "0%" } } } } ] } ])
        const root = await chartOf(deck, "Combo")
        expect(groups(root)).toEqual([ "c:barChart clustered Revenue 2094734554,2094734552,2094734556",
            "c:lineChart standard Margin 2094734558,2094734557" ])
        expect(axes(root)).toEqual([ "c:catAx 2094734554 0 b 2094734552 autoZero", "c:valAx 2094734552 0 l 2094734554 autoZero",
            "c:valAx 2094734557 0 r 2094734558 max", "c:catAx 2094734558 1 b 2094734557 autoZero" ])
        const y2 = childrenOf(firstElement(root, "c:plotArea"), [ "c:valAx" ])[1] as Element
        expect(elements(y2, "a:t").map((t) => t.textContent)).toEqual([ "Margin" ])
        expect(firstElement(y2, "c:numFmt")?.getAttribute("formatCode")).toBe("0%")
        expect([ "c:max", "c:min" ].map((t) => firstElement(y2, t)?.getAttribute("val"))).toEqual([ "0.5", "0" ])
        expect(firstElement(y2, "c:majorGridlines")).toBeNull()
        /*  the line keeps its plot order, index and colour (the second one)  */
        const line = firstElement(root, "c:lineChart") as Element
        const ser = firstElement(line, "c:ser") as Element
        expect([ "c:idx", "c:order" ].map((t) => firstElement(ser, t)?.getAttribute("val"))).toEqual([ "1", "1" ])
        expect(firstElement(firstElement(ser, "c:spPr") as Element, "a:srgbClr")?.getAttribute("val")).toBe("C0504D")
        expect(childrenOf(ser).map((c) => c.nodeName)).toEqual([ "c:idx", "c:order", "c:tx", "c:spPr", "c:marker", "c:dLbls", "c:cat",
            "c:val", "c:smooth" ])
        expect(await readBack("Combo")).toEqual({ type: "column", categories: [ "Q1", "Q2", "Q3" ], series: [
            { name: "Revenue", values: [ 10, 20, 30 ] },
            { name: "Margin", values: [ 0.1, 0.15, 0.2 ], type: "line", axis: "secondary" } ] })
    })

    it("combines areas, stacked columns and lines on one axis, areas behind columns behind lines", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "chart", name: "Mix", frame: { x: 1, y: 1, w: 7, h: 4 },
            data: { type: "line", categories: [ "a", "b" ], series: [ { name: "L", values: [ 1, 2 ] },
                { name: "S1", values: [ 2, 1 ], type: "columnStacked" }, { name: "S2", values: [ 1, 1 ], type: "columnStacked" },
                { name: "A", values: [ 3, 3 ], type: "area" } ] } } ] } ])
        const root = await chartOf(deck, "Mix")
        expect(groups(root).map((g) => g.split(" ").slice(0, 3).join(" "))).toEqual([ "c:areaChart standard A",
            "c:barChart stacked S1,S2", "c:lineChart - L" ])
        expect(axes(root)).toHaveLength(2)
        const back = await readBack("Mix")
        expect(back).toEqual({ type: "line", categories: [ "a", "b" ], series: [ { name: "L", values: [ 1, 2 ] },
            { name: "S1", values: [ 2, 1 ], type: "columnStacked" }, { name: "S2", values: [ 1, 1 ], type: "columnStacked" },
            { name: "A", values: [ 3, 3 ], type: "area" } ] })

        /*  what state reads passes back to el.add as it is  */
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "chart", name: "Again", frame: { x: 1, y: 5, w: 7, h: 2 },
            data: back } ] } ])
        expect(await readBack("Again")).toEqual(back)
    })

    it("leaves a chart of one type as it was", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "chart", name: "Plain", frame: { x: 1, y: 1, w: 4, h: 3 }, data: COLUMNS },
            { type: "chart", name: "Typed", frame: { x: 5, y: 1, w: 4, h: 3 },
                data: { ...COLUMNS, series: COLUMNS.series.map((s) => ({ ...s, type: "column", axis: "primary" })) } } ] } ])
        expect(groups(await chartOf(deck, "Typed"))).toEqual(groups(await chartOf(deck, "Plain")))
        expect(await readBack("Typed")).toEqual(await readBack("Plain"))
    })

    it("draws markers on lineMarkers charts only, a line series of a combination as its chart", async () => {
        const two = { categories: [ "a", "b" ], series: [ { name: "S", values: [ 1, 2 ] }, { name: "T", values: [ 2, 1 ], type: "column" } ] }
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "chart", name: "Line", frame: { x: 0.5, y: 0.5, w: 4, h: 3 }, data: { type: "line", ...two, series: two.series.slice(0, 1) } },
            { type: "chart", name: "Marked", frame: { x: 5, y: 0.5, w: 4, h: 3 },
                data: { type: "lineMarkers", ...two, series: two.series.slice(0, 1) } },
            { type: "chart", name: "Combo", frame: { x: 0.5, y: 4, w: 4, h: 3 }, data: { ...COLUMNS,
                series: [ COLUMNS.series[0], { ...COLUMNS.series[1], type: "line" } ] } },
            { type: "chart", name: "LineCombo", frame: { x: 5, y: 4, w: 4, h: 3 }, data: { type: "line", ...two } },
            { type: "chart", name: "MarkedCombo", frame: { x: 9.5, y: 4, w: 3.5, h: 3 }, data: { type: "lineMarkers", ...two } } ] } ])
        const symbols = async (name: string): Promise<string[]> =>
            elements(firstElement(await chartOf(deck, name), "c:lineChart") as Element, "c:ser")
                .map((ser) => firstElement(firstElement(ser, "c:marker") as Element, "c:symbol")?.getAttribute("val") ?? "-")
        expect(await symbols("Line")).toEqual([ "none" ])
        expect(await symbols("Marked")).toEqual([ "circle" ])
        expect(await symbols("Combo")).toEqual([ "none" ])
        expect(await symbols("LineCombo")).toEqual([ "none" ])
        expect(await symbols("MarkedCombo")).toEqual([ "circle" ])

        /*  in place: a series turned into a line takes the markers of the
            chart's lines, none without lines  */
        await apply(deck, [ { op: "el.set", slide: "0", name: "LineCombo", data: { series: [ { name: "S", values: [ 1, 2 ] },
            { name: "T", values: [ 2, 1 ], type: "line" } ] } },
        { op: "el.set", slide: "0", name: "MarkedCombo", data: { series: [ { name: "S", values: [ 1, 2 ] },
            { name: "T", values: [ 2, 1 ], type: "line" } ] } },
        { op: "el.set", slide: "0", name: "Combo", data: { series: [ { name: "Revenue", values: [ 1, 2, 3 ], type: "line" },
            { name: "Margin", values: [ 0.1, 0.15, 0.2 ] } ] } } ])
        expect(await symbols("LineCombo")).toEqual([ "none", "none" ])
        expect(await symbols("MarkedCombo")).toEqual([ "circle", "circle" ])
        expect(await symbols("Combo")).toEqual([ "none", "none" ])
    })
})

describe("el.set data with series types and axes", () => {
    it("moves a series of an existing chart to a line on the secondary axis and back", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "chart", name: "Bars", frame: { x: 1, y: 1, w: 7, h: 4 },
            data: COLUMNS } ] } ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "Bars", data: { series: [ { name: "Revenue", values: [ 10, 20, 30 ] },
            { name: "Margin", values: [ 0.1, 0.15, 0.2 ], type: "line", axis: "secondary" } ] } } ])
        let root = await chartOf(deck, "Bars")
        expect(groups(root).map((g) => g.split(" ").slice(0, 3).join(" "))).toEqual([ "c:barChart clustered Revenue",
            "c:lineChart standard Margin" ])
        expect(axes(root)).toHaveLength(4)
        expect(await readBack("Bars")).toMatchObject({ type: "column", series: [ { name: "Revenue" },
            { name: "Margin", type: "line", axis: "secondary" } ] })

        /*  a series without type or axis stays where it is; a new one
            joins the one before it  */
        await apply(deck, [ { op: "el.set", slide: "0", name: "Bars", data: { series: [ { name: "Revenue", values: [ 1, 2, 3 ] },
            { name: "Margin", values: [ 0.3, 0.2, 0.1 ] }, { name: "Share", values: [ 0.5, 0.4, 0.3 ] } ] } } ])
        expect(await readBack("Bars")).toMatchObject({ series: [ { name: "Revenue" }, { name: "Margin", type: "line", axis: "secondary" },
            { name: "Share", type: "line", axis: "secondary" } ] })

        /*  back: the secondary axes go with the last series on them  */
        await apply(deck, [ { op: "el.set", slide: "0", name: "Bars", data: { series: [ { name: "Revenue", values: [ 1, 2, 3 ] },
            { name: "Margin", values: [ 0.3, 0.2, 0.1 ], type: "column", axis: "primary" } ] } } ])
        root = await chartOf(deck, "Bars")
        expect(groups(root).map((g) => g.split(" ").slice(0, 3).join(" "))).toEqual([ "c:barChart clustered Revenue,Margin" ])
        expect(axes(root)).toHaveLength(2)
        expect(await readBack("Bars")).toEqual({ type: "column", categories: [ "Q1", "Q2", "Q3" ], series: [
            { name: "Revenue", values: [ 1, 2, 3 ] }, { name: "Margin", values: [ 0.3, 0.2, 0.1 ] } ] })
    })

    it("patches the series of a chart planned in the same document, keeping their types", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "chart", name: "New", frame: { x: 1, y: 1, w: 7, h: 4 },
            data: { ...COLUMNS, series: [ COLUMNS.series[0], { ...COLUMNS.series[1], type: "line", axis: "secondary" } ] } } ] },
        { op: "el.set", slide: "0", name: "New", data: { series: [ { name: "Revenue", values: [ 5, 6, 7 ] },
            { name: "Margin", values: [ 0.5, 0.6, 0.7 ] } ] } } ])
        expect(await readBack("New")).toMatchObject({ series: [ { name: "Revenue", values: [ 5, 6, 7 ] },
            { name: "Margin", type: "line", axis: "secondary" } ] })
    })

    it("fails at plan time for what a combination cannot take", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "chart", name: "Pie", frame: { x: 1, y: 1, w: 3, h: 3 }, data: { type: "pie", categories: [ "a", "b" ],
                series: [ { name: "P", values: [ 1, 2 ] } ] } },
            { type: "chart", name: "Hbar", frame: { x: 5, y: 1, w: 3, h: 3 }, data: { type: "bar", categories: [ "a", "b" ],
                series: [ { name: "B", values: [ 1, 2 ] }, { name: "C", values: [ 2, 1 ] } ] } },
            { type: "chart", name: "Cols", frame: { x: 1, y: 4, w: 3, h: 3 }, data: COLUMNS } ] } ])
        const add = (data: unknown): unknown[] => [ { op: "el.add", slide: "0", elements: [ { type: "chart", frame: { x: 1, y: 1, w: 3, h: 3 },
            data } ] } ]
        expect(await failure(deck, add({ type: "pie", categories: [ "a" ], series: [ { name: "P", values: [ 1 ], type: "line" } ] })))
            .toBe("E_SCHEMA")
        expect(await failure(deck, add({ ...COLUMNS, series: COLUMNS.series.map((s) => ({ ...s, axis: "secondary" })) }))).toBe("E_SCHEMA")
        expect(await failure(deck, add({ ...COLUMNS, axes: { y2: { title: "x" } } }))).toBe("E_SCHEMA")
        expect(await failure(deck, add({ ...COLUMNS, stacked: "percent", series: [ COLUMNS.series[0], { ...COLUMNS.series[1], type: "line" } ] })))
            .toBe("E_SCHEMA")
        expect(await failure(deck, add({ ...COLUMNS, labels: { position: "outsideEnd" },
            series: [ COLUMNS.series[0], { ...COLUMNS.series[1], type: "line" } ] }))).toBe("E_SCHEMA")
        const set = (name: string, series: unknown[]): unknown[] => [ { op: "el.set", slide: "0", name, data: { series } } ]
        expect(await failure(deck, set("Pie", [ { name: "P", values: [ 1, 2 ], type: "line" } ]))).toBe("E_SCHEMA")
        expect(await failure(deck, set("Hbar", [ { name: "B", values: [ 1, 2 ] }, { name: "C", values: [ 2, 1 ], axis: "secondary" } ])))
            .toBe("E_SCHEMA")
        expect(await failure(deck, set("Cols", [ { name: "R", values: [ 1, 2, 3 ], axis: "secondary" },
            { name: "M", values: [ 1, 2, 3 ], axis: "secondary" } ]))).toBe("E_SCHEMA")
        expect(await failure(deck, set("Cols", [ { name: "R", values: [ 1, 2, 3 ], type: "bar" } ]))).toBe("E_SCHEMA")
    })
})
