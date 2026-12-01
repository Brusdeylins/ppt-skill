/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: el.set `data` rewrites the data of an existing chart in
**  place -- caches, point counts, series names, formulas and the embedded
**  workbook's cells and table (a table no sheet lists goes, at generation
**  too) -- for every chart type pptc generates and
**  for a chart part written the way PowerPoint writes it (string
**  categories, theme colours, unique series ids, a calculation chain).
**  Series grow from the last one with the next colour or shrink at the
**  end, formatting stays, a planned chart is patched, mismatching data
**  fails with E_SCHEMA, other slides keep their bytes, and `state --level
**  full` reads the data back.
*/

import { beforeEach, describe, expect, it } from "vitest"
import { readFileSync, writeFileSync } from "node:fs"
import JSZip from "jszip"
import type { Document, Element } from "@xmldom/xmldom"
import { relTargets, relsPartOf } from "../../src/engine/parts.js"
import { NS_R, elements, firstElement, parseXml, serializeXml } from "../../src/engine/xml.js"
import { apply, attrs, failure, freshDeck, stateOf } from "../util/elements.js"

/**  the charts of the test deck: one per type pptc generates  */
const CHARTS: Record<string, unknown> = {
    Bars: { type: "column", categories: [ "Q1", "Q2", "Q3" ], series: [ { name: "A", values: [ 1, 2, 3 ] }, { name: "B", values: [ 4, 5, 6 ] } ],
        labels: { format: "0.0" }, axes: { y: { format: "#,##0" } } },
    Lines: { type: "lineMarkers", categories: [ "a", "b" ], series: [ { name: "L", values: [ 1, 2 ] } ], colors: [ "accent2" ] },
    Pie: { type: "pie", categories: [ "x", "y", "z" ], series: [ { name: "P", values: [ 1, 2, 3 ] } ], labels: { percent: true } },
    Area: { type: "areaStacked", categories: [ "a", "b" ], series: [ { name: "A1", values: [ 1, 2 ] }, { name: "A2", values: [ 2, 1 ] } ] },
    Scatter: { type: "scatter", series: [ { name: "S", x: [ 1, 2, 3 ], y: [ 3, 1, 2 ] } ] },
    Ring: { type: "doughnut", categories: [ "a", "b" ], series: [ { name: "D", values: [ 1, 3 ] } ], holeSize: 60 },
    Bubbles: { type: "bubble", series: [ { name: "U", x: [ 1, 2 ], y: [ 2, 3 ], size: [ 4, 5 ] } ] }
}

let deck: string

/**  the deck as a zip  */
const zipOf = async (): Promise<JSZip> => await JSZip.loadAsync(readFileSync(deck))

/**  the chart part, its DOM and its workbook part of a chart on slide 0  */
const chartParts = async (name: string): Promise<{ part: string, doc: Document, book: string | null, zip: JSZip }> => {
    const zip = await zipOf()
    const state = await stateOf(deck)
    const slide = state.slides[0] as { part: string }
    const doc = parseXml(await (zip.file(slide.part) as JSZip.JSZipObject).async("string"))
    const cNvPr = elements(doc, "p:cNvPr").find((el) => (el.getAttribute("name") ?? "").startsWith(`${name}-`)) as Element
    const rid = firstElement(cNvPr.parentNode?.parentNode as Element, "c:chart")?.getAttributeNS(NS_R, "id")
    const rels = relTargets(slide.part, parseXml(await (zip.file(relsPartOf(slide.part)) as JSZip.JSZipObject).async("string")))
    const part = rels.find((r) => r.id === rid)?.target as string
    const chartDoc = parseXml(await (zip.file(part) as JSZip.JSZipObject).async("string"))
    const chartRels = zip.file(relsPartOf(part)) === null ? []
        : relTargets(part, parseXml(await (zip.file(relsPartOf(part)) as JSZip.JSZipObject).async("string")))
    return { part, doc: chartDoc, book: chartRels.find((r) => r.kind === "package")?.target ?? null, zip }
}

/**  the cells of an embedded workbook's first sheet (`A1` to its text) and
     its table range  */
const workbook = async (name: string): Promise<{ cells: Record<string, string>, table: string | null, dimension: string | null }> => {
    const { book, zip } = await chartParts(name)
    const inner = await JSZip.loadAsync(await (zip.file(book as string) as JSZip.JSZipObject).async("nodebuffer"))
    const text = async (p: string): Promise<string | null> => await inner.file(p)?.async("string") ?? null
    const sst = parseXml(await text("xl/sharedStrings.xml") ?? "<sst/>")
    const strings = elements(sst, "si").map((si) => elements(si, "t").map((t) => t.textContent ?? "").join(""))
    const sheet = parseXml(await text("xl/worksheets/sheet1.xml") as string)
    const cells: Record<string, string> = {}
    for (const c of elements(sheet, "c")) {
        const v = firstElement(c, "v")?.textContent ?? ""
        cells[c.getAttribute("r") ?? ""] = c.getAttribute("t") === "s" ? strings[Number(v)] ?? "?" : v
    }
    const table = await text("xl/tables/table1.xml")
    return { cells, table: table === null ? null : parseXml(table).documentElement?.getAttribute("ref") ?? null,
        dimension: firstElement(sheet, "dimension")?.getAttribute("ref") ?? null }
}

/**  rewrite the embedded workbook of a chart on slide 0  */
const rewriteBook = async (name: string, edit: (inner: JSZip) => Promise<void>): Promise<void> => {
    const { book, zip } = await chartParts(name)
    const inner = await JSZip.loadAsync(await (zip.file(book as string) as JSZip.JSZipObject).async("nodebuffer"))
    await edit(inner)
    zip.file(book as string, await inner.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }))
    writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }))
}

/**  give a chart's workbook a table over its data block -- listed by the
     sheet, as PowerPoint's workbooks carry one, or unlisted with a stray
     apostrophe in its range, as the generator wrote it up to 1.2  */
const addTable = async (name: string, ref: string, columns: string[], listed = true): Promise<void> => {
    await rewriteBook(name, async (inner) => {
        const cols = columns.map((c, i) => `<tableColumn id="${i + 1}" name="${c}"/>`).join("")
        inner.file("xl/tables/table1.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"1\" name=\"Table1\" "
            + `displayName="Table1" ref="${ref}${listed ? "" : "'"}" totalsRowShown="0"><tableColumns count="${columns.length}">${cols}`
            + "</tableColumns><tableStyleInfo showFirstColumn=\"0\" showLastColumn=\"0\" showRowStripes=\"1\" showColumnStripes=\"0\"/></table>")
        inner.file("xl/worksheets/_rels/sheet1.xml.rels", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
            + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" "
            + "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/table1.xml\"/></Relationships>")
        const ct = await (inner.file("[Content_Types].xml") as JSZip.JSZipObject).async("string")
        inner.file("[Content_Types].xml", ct.replace("</Types>", "<Override PartName=\"/xl/tables/table1.xml\" "
            + "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/></Types>"))
        if (listed) {
            const sheet = await (inner.file("xl/worksheets/sheet1.xml") as JSZip.JSZipObject).async("string")
            inner.file("xl/worksheets/sheet1.xml", sheet.replace("</worksheet>", "<tableParts count=\"1\"><tablePart r:id=\"rId1\"/></tableParts></worksheet>"))
        }
    })
}

/**  the cached point values of every series' data source of a role  */
const cached = (doc: Document, role: string): string[][] =>
    elements(doc, "c:ser").map((ser) => elements(firstElement(ser, role) ?? ser, "c:v").map((v) => v.textContent ?? ""))

/**  the formulas of every series' data source of a role  */
const formulas = (doc: Document, role: string): string[] =>
    elements(doc, "c:ser").map((ser) => firstElement(firstElement(ser, role) ?? ser, "c:f")?.textContent ?? "-")

/**  an el.set data op on slide 0  */
const setData = (name: string, data: unknown): unknown => ({ op: "el.set", slide: "0", name, data })

/**  the chart data `state` reads back  */
const readBack = async (name: string): Promise<unknown> =>
    (await stateOf(deck)).slides[0]?.shapes.find((s) => s.name.startsWith(`${name}-`))?.chart

beforeEach(async () => {
    deck = await freshDeck("chart-data.pptx")
    await apply(deck, [
        { op: "slide.add", layout: "DEFAULT", ref: "c" },
        { op: "el.add", slide: "$c", elements: Object.entries(CHARTS).map(([ name, data ], i) =>
            ({ type: "chart", name, frame: { x: 0.3 + (i % 4) * 3.2, y: 0.3 + Math.floor(i / 4) * 3.5, w: 3, h: 3 }, data })) },
        { op: "slide.add", layout: "DEFAULT", ref: "o" },
        { op: "el.add", slide: "$o", elements: [ { type: "chart", name: "Other", frame: { x: 1, y: 1, w: 4, h: 3 },
            data: { type: "bar", categories: [ "a" ], series: [ { name: "o", values: [ 1 ] } ] } } ] }
    ])
})

describe("el.set data on a pptc chart", () => {
    it("updates the values of every chart type in place, keeping its point count and format", async () => {
        const before = await chartParts("Bars")
        await apply(deck, [
            setData("Bars", { series: [ { name: "A", values: [ 7, 8, 9 ] }, { name: "B", values: [ 1.5, 2.5, 3.5 ] } ] }),
            setData("Lines", { categories: [ "c", "d" ], series: [ { name: "M", values: [ 5, 6 ] } ] }),
            setData("Pie", { categories: [ "u", "v", "w" ], series: [ { name: "P", values: [ 3, 2, 1 ] } ] }),
            setData("Area", { series: [ { name: "A1", values: [ 9, 9 ] }, { name: "A2", values: [ 8, 8 ] } ] }),
            setData("Scatter", { series: [ { name: "S", x: [ 4, 5, 6 ], y: [ 6, 5, 4 ] } ] }),
            setData("Ring", { series: [ { name: "D", values: [ 2, 2 ] } ] }),
            setData("Bubbles", { series: [ { name: "U", x: [ 3, 4 ], y: [ 5, 6 ], size: [ 7, 8 ] } ] })
        ])
        const bars = await chartParts("Bars")
        expect(cached(bars.doc, "c:val")).toEqual([ [ "7", "8", "9" ], [ "1.5", "2.5", "3.5" ] ])
        expect(cached(bars.doc, "c:cat")).toEqual([ [ "Q1", "Q2", "Q3" ], [ "Q1", "Q2", "Q3" ] ])
        /*  everything but the numbers stays  */
        const strip = (doc: Document): string => serializeXml(doc).replace(/<c:v>[^<]*<\/c:v>/g, "").replace(/>\s+</g, "><")
        expect(strip(bars.doc)).toBe(strip(before.doc))
        expect((await workbook("Bars")).cells).toMatchObject({ B1: "A", C1: "B", A2: "Q1", B2: "7", C4: "3.5" })
        expect(await readBack("Lines")).toEqual({ type: "line", categories: [ "c", "d" ], series: [ { name: "M", values: [ 5, 6 ] } ] })
        expect(await readBack("Pie")).toEqual({ type: "pie", categories: [ "u", "v", "w" ], series: [ { name: "P", values: [ 3, 2, 1 ] } ] })
        expect(await readBack("Area")).toMatchObject({ type: "areaStacked", series: [ { values: [ 9, 9 ] }, { values: [ 8, 8 ] } ] })
        expect(await readBack("Scatter")).toEqual({ type: "scatter", series: [ { name: "S", x: [ 4, 5, 6 ], y: [ 6, 5, 4 ] } ] })
        expect(await readBack("Ring")).toMatchObject({ type: "doughnut", series: [ { values: [ 2, 2 ] } ] })
        expect(await readBack("Bubbles")).toEqual({ type: "bubble", series: [ { name: "U", x: [ 3, 4 ], y: [ 5, 6 ], size: [ 7, 8 ] } ] })
        const lines = await workbook("Lines")
        expect(lines.cells).toMatchObject({ A2: "c", A3: "d", B1: "M", B2: "5", B3: "6" })
        const bubbles = await workbook("Bubbles")
        expect(bubbles.cells).toMatchObject({ A2: "3", A3: "4", B1: "U", B2: "5", B3: "6", C2: "7", C3: "8" })
    })

    it("grows series and categories: the new series cloned from the last one with the next colour", async () => {
        await addTable("Bars", "A1:C4", [ "Column1", "A", "B" ])
        await apply(deck, [ setData("Bars", { categories: [ "Q1", "Q2", "Q3", "Q4" ], series: [
            { name: "A", values: [ 1, 2, 3, 4 ] }, { name: "B", values: [ 4, 5, 6, 7 ] }, { name: "C", values: [ 7, 8, 9, 10 ] },
            { name: "D", values: [ 0, 0, 0, 1 ] } ] }) ])
        const { doc } = await chartParts("Bars")
        expect(attrs(doc.documentElement as Element, "c:idx", "val").slice(0, 4)).toEqual([ "0", "1", "2", "3" ])
        expect(attrs(doc.documentElement as Element, "c:order", "val")).toEqual([ "0", "1", "2", "3" ])
        const colors = elements(doc, "c:ser").map((ser) => firstElement(firstElement(ser, "c:spPr") as Element, "a:srgbClr")?.getAttribute("val"))
        expect(colors).toEqual([ "4F81BD", "C0504D", "9BBB59", "8064A2" ])
        /*  the labels' number format goes along  */
        expect(elements(doc, "c:ser").map((ser) => firstElement(ser, "c:numFmt")?.getAttribute("formatCode"))).toEqual([ "0.0", "0.0", "0.0", "0.0" ])
        expect(formulas(doc, "c:val")).toEqual([ "Sheet1!$B$2:$B$5", "Sheet1!$C$2:$C$5", "Sheet1!$D$2:$D$5", "Sheet1!$E$2:$E$5" ])
        expect(formulas(doc, "c:tx")).toEqual([ "Sheet1!$B$1", "Sheet1!$C$1", "Sheet1!$D$1", "Sheet1!$E$1" ])
        expect(formulas(doc, "c:cat")).toEqual(new Array(4).fill("Sheet1!$A$2:$A$5"))
        expect(attrs(doc.documentElement as Element, "c:ptCount", "val")).not.toContain("3")
        const book = await workbook("Bars")
        expect(book.cells).toMatchObject({ A5: "Q4", D1: "C", E1: "D", D5: "10", E5: "1" })
        expect(book.table).toBe("A1:E5")
        expect(book.dimension).toBe("A1:E5")
    })

    it("shrinks series and categories: trailing ones go, their cells are emptied", async () => {
        await addTable("Bars", "A1:C4", [ "Column1", "A", "B" ])
        await apply(deck, [ setData("Bars", { categories: [ "H1", "H2" ], series: [ { name: "Only", values: [ 10, 20 ] } ] }) ])
        const { doc } = await chartParts("Bars")
        expect(elements(doc, "c:ser")).toHaveLength(1)
        expect(cached(doc, "c:val")).toEqual([ [ "10", "20" ] ])
        expect(formulas(doc, "c:val")).toEqual([ "Sheet1!$B$2:$B$3" ])
        const book = await workbook("Bars")
        expect(Object.keys(book.cells).sort()).toEqual([ "A1", "A2", "A3", "B1", "B2", "B3" ])
        expect(book.cells).toMatchObject({ A2: "H1", B1: "Only", B3: "20" })
        expect(book.table).toBe("A1:B3")
        expect(await readBack("Bars")).toEqual({ type: "column", categories: [ "H1", "H2" ], series: [ { name: "Only", values: [ 10, 20 ] } ] })
    })

    it("grows a theme-coloured line chart and a scatter chart", async () => {
        await apply(deck, [
            setData("Lines", { categories: [ "a", "b" ], series: [ { name: "L", values: [ 1, 2 ] }, { name: "N", values: [ 2, 1 ] } ] }),
            setData("Scatter", { series: [ { name: "S", x: [ 1, 2 ], y: [ 1, 2 ] }, { name: "T", x: [ 1, 2 ], y: [ 2, 1 ] } ] })
        ])
        const lines = (await chartParts("Lines")).doc
        const scheme = elements(lines, "c:ser").map((ser) => [ ...new Set(elements(ser, "a:schemeClr").map((c) => c.getAttribute("val"))) ])
        expect(scheme).toEqual([ [ "accent2" ], [ "accent3" ] ])
        const scatter = (await chartParts("Scatter")).doc
        expect(formulas(scatter, "c:xVal")).toEqual([ "Sheet1!$A$2:$A$3", "Sheet1!$A$2:$A$3" ])
        expect(formulas(scatter, "c:yVal")).toEqual([ "Sheet1!$B$2:$B$3", "Sheet1!$C$2:$C$3" ])
        expect((await workbook("Scatter")).cells).toMatchObject({ A2: "1", B1: "S", C1: "T", C2: "2", C3: "1" })
    })

    it("writes every chart workbook without a table part no sheet lists", async () => {
        for (const name of Object.keys(CHARTS)) {
            const { book, zip } = await chartParts(name)
            const inner = await JSZip.loadAsync(await (zip.file(book as string) as JSZip.JSZipObject).async("nodebuffer"))
            expect(Object.keys(inner.files).filter((f) => f.includes("table")), name).toEqual([])
            expect(await (inner.file("[Content_Types].xml") as JSZip.JSZipObject).async("string"), name).not.toContain("table")
        }
    })

    it("drops the unlisted table of an older workbook and keeps a listed one", async () => {
        await addTable("Bars", "A1:C4", [ "Column1", "A", "B" ], false)
        await addTable("Pie", "A1:B4", [ "Column1", "P" ])
        await apply(deck, [ setData("Bars", { series: [ { name: "A", values: [ 7, 8, 9 ] }, { name: "B", values: [ 1, 2, 3 ] } ] }),
            setData("Pie", { categories: [ "u", "v", "w" ], series: [ { name: "P", values: [ 3, 2, 1 ] } ] }) ])
        const { book, zip } = await chartParts("Bars")
        const inner = await JSZip.loadAsync(await (zip.file(book as string) as JSZip.JSZipObject).async("nodebuffer"))
        expect(Object.keys(inner.files).filter((f) => f.includes("table") || f.includes("_rels/sheet"))).toEqual([])
        expect(await (inner.file("[Content_Types].xml") as JSZip.JSZipObject).async("string")).not.toContain("table")
        expect((await workbook("Bars")).cells).toMatchObject({ B2: "7", C4: "3" })
        expect((await workbook("Pie")).table).toBe("A1:B4")
    })

    it("keeps the other charts and slides byte-identical", async () => {
        const before = await zipOf()
        const bars = (await chartParts("Bars")).part
        await apply(deck, [ setData("Bars", { series: [ { name: "A", values: [ 0, 0, 0 ] }, { name: "B", values: [ 1, 1, 1 ] } ] }) ])
        const after = await zipOf()
        const changed: string[] = []
        for (const name of Object.keys(before.files).filter((f) => !f.endsWith("/")))
            if (!(await (before.file(name) as JSZip.JSZipObject).async("nodebuffer"))
                .equals(await (after.file(name) as JSZip.JSZipObject).async("nodebuffer")))
                changed.push(name)
        const book = (await chartParts("Bars")).book as string
        expect(changed.filter((p) => p.startsWith("ppt/charts/") || p.startsWith("ppt/embeddings/") || p.startsWith("ppt/slides/")))
            .toEqual([ bars, book ].sort())
    })

    it("changes the rev, also on a copy in the same document", async () => {
        const rev = (await stateOf(deck)).rev
        await apply(deck, [
            { op: "slide.copy", slide: "0", ref: "k" },
            { op: "el.set", slide: "$k", name: "Pie", data: { series: [ { name: "P", values: [ 5, 5, 5 ] } ] } }
        ])
        const state = await stateOf(deck)
        expect(state.rev).not.toBe(rev)
        expect(state.slides[1]?.shapes.find((s) => s.name.startsWith("Pie-"))?.chart?.series[0]?.values).toEqual([ 5, 5, 5 ])
        expect(state.slides[0]?.shapes.find((s) => s.name.startsWith("Pie-"))?.chart?.series[0]?.values).toEqual([ 1, 2, 3 ])
    })

    it("patches a chart planned earlier in the same document", async () => {
        await apply(deck, [
            { op: "el.add", slide: "0", elements: [ { type: "chart", name: "Fresh", frame: { x: 1, y: 4, w: 3, h: 2 },
                data: { type: "column", categories: [ "a" ], series: [ { name: "s", values: [ 1 ] } ], legend: "top" } } ] },
            setData("Fresh", { categories: [ "a", "b" ], series: [ { name: "s", values: [ 1, 2 ] }, { name: "t", values: [ 3, 4 ] } ] })
        ])
        expect(await readBack("Fresh")).toEqual({ type: "column", categories: [ "a", "b" ],
            series: [ { name: "s", values: [ 1, 2 ] }, { name: "t", values: [ 3, 4 ] } ] })
        expect(attrs((await chartParts("Fresh")).doc.documentElement as Element, "c:legendPos", "val")).toEqual([ "t" ])
    })

    it("rejects data that does not fit the chart with E_SCHEMA, writing nothing", async () => {
        const bytes = readFileSync(deck)
        const cases: unknown[] = [
            setData("Bars", { series: [ { name: "A", values: [ 1, 2 ] } ] }),
            setData("Bars", { categories: [ "a", "b" ], series: [ { name: "A", values: [ 1, 2, 3 ] } ] }),
            setData("Bars", { series: [ { name: "A", x: [ 1 ], y: [ 2 ] } ] }),
            setData("Scatter", { categories: [ "a" ], series: [ { name: "S", values: [ 1 ] } ] }),
            setData("Scatter", { series: [ { name: "S", x: [ 1 ], y: [ 2 ], size: [ 1 ] } ] }),
            setData("Bubbles", { series: [ { name: "U", x: [ 1 ], y: [ 2 ] } ] }),
            setData("Scatter", { series: [ { name: "S", x: [ 1, 2 ], y: [ 2 ] } ] })
        ]
        for (const op of cases)
            expect(await failure(deck, [ op ]), JSON.stringify(op)).toBe("E_SCHEMA")
        const box = { op: "el.add", slide: "0", elements: [ { type: "textbox", name: "Txt", frame: { x: 1, y: 6, w: 2, h: 1 }, text: "t" } ] }
        expect(await failure(deck, [ box, { op: "el.set", slide: "0", name: "Txt", data: { categories: [ "a" ],
            series: [ { name: "s", values: [ 1 ] } ] } } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [
            { op: "el.add", slide: "0", elements: [ { type: "chart", name: "Fresh", frame: { x: 1, y: 4, w: 3, h: 2 },
                data: { type: "pie", categories: [ "a", "b" ], series: [ { name: "s", values: [ 1, 2 ] } ] } } ] },
            setData("Fresh", { series: [ { name: "s", values: [ 1 ] } ] }) ])).toBe("E_SCHEMA")
        expect(readFileSync(deck).equals(bytes)).toBe(true)
    })
})

/**  rewrite a part of the deck  */
const rewrite = async (part: string, edit: (doc: Document) => void): Promise<void> => {
    const zip = await zipOf()
    const doc = parseXml(await (zip.file(part) as JSZip.JSZipObject).async("string"))
    edit(doc)
    zip.file(part, serializeXml(doc))
    writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }))
}

/**  the chart namespace  */
const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"

/**  turn pptc's single-level category references into the string
     references PowerPoint writes (optionally with two levels), give every
     series a unique id and a theme accent  */
const asPowerPoint = (levels: 1 | 2) => (doc: Document): void => {
    for (const [ i, ser ] of elements(doc, "c:ser").entries()) {
        const cat = firstElement(ser, "c:cat") as Element
        const old = firstElement(cat, "c:multiLvlStrRef") as Element
        const f = firstElement(old, "c:f")?.textContent ?? ""
        const values = elements(old, "c:v").map((v) => v.textContent ?? "")
        const pts = (vs: string[]): string => vs.map((v, k) => `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join("")
        const xml = levels === 1
            ? `<c:strRef xmlns:c="${NS_C}"><c:f>${f}</c:f><c:strCache><c:ptCount val="${values.length}"/>${pts(values)}</c:strCache></c:strRef>`
            : `<c:multiLvlStrRef xmlns:c="${NS_C}"><c:f>${f.replace(/\$A\$(\d+)$/, "$$B$$$1")}</c:f><c:multiLvlStrCache>`
                + `<c:ptCount val="${values.length}"/><c:lvl>${pts(values)}</c:lvl><c:lvl>${pts([ "Year" ])}</c:lvl></c:multiLvlStrCache></c:multiLvlStrRef>`
        cat.replaceChild(parseXml(xml).documentElement as Element, old)
        for (const color of elements(firstElement(ser, "c:spPr") as Element, "a:srgbClr")) {
            const scheme = doc.createElementNS(color.namespaceURI, "a:schemeClr")
            scheme.setAttribute("val", `accent${i + 1}`)
            color.parentNode?.replaceChild(scheme, color)
        }
        ser.appendChild(parseXml(`<c:extLst xmlns:c="${NS_C}"><c:ext uri="{C3380CC4-5D6E-409C-BE32-E72D297353CC}" `
            + `xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart"><c16:uniqueId val="{0000000${i}-AB12-4C24-B6E1-5C3D3A0A2F3B}"/>`
            + "</c:ext></c:extLst>").documentElement as Element)
    }
}

describe("el.set data on a chart written like PowerPoint", () => {
    it("keeps string references, gives clones the next accent and a unique id", async () => {
        const { part } = await chartParts("Bars")
        await rewrite(part, asPowerPoint(1))
        expect(await readBack("Bars")).toMatchObject({ categories: [ "Q1", "Q2", "Q3" ] })
        await apply(deck, [ setData("Bars", { categories: [ "Q1", "Q2", "Q3", "Q4" ], series: [
            { name: "A", values: [ 1, 2, 3, 4 ] }, { name: "B", values: [ 4, 5, 6, 7 ] }, { name: "C", values: [ 7, 8, 9, 10 ] } ] }) ])
        const { doc } = await chartParts("Bars")
        expect(elements(doc, "c:strRef").length).toBeGreaterThan(0)
        expect(elements(doc, "c:multiLvlStrRef")).toHaveLength(0)
        expect(cached(doc, "c:cat")[2]).toEqual([ "Q1", "Q2", "Q3", "Q4" ])
        expect(elements(doc, "c:ser").map((ser) => firstElement(firstElement(ser, "c:spPr") as Element, "a:schemeClr")?.getAttribute("val")))
            .toEqual([ "accent1", "accent2", "accent3" ])
        const ids = elements(doc, "c16:uniqueId").map((u) => u.getAttribute("val"))
        expect(new Set(ids).size).toBe(3)
        expect(ids[2]).toBe("{00000002-AB12-4C24-B6E1-5C3D3A0A2F3B}")
    })

    it("keeps multi-level categories when the data leaves them out, rejects new ones", async () => {
        const { part } = await chartParts("Bars")
        await rewrite(part, asPowerPoint(2))
        expect(await readBack("Bars")).toMatchObject({ multiLevel: true, categories: [ "Q1", "Q2", "Q3" ] })
        expect(await failure(deck, [ setData("Bars", { categories: [ "a", "b", "c" ], series: [ { name: "A", values: [ 1, 2, 3 ] } ] }) ]))
            .toBe("E_SCHEMA")
        const warnings = await apply(deck, [ setData("Bars", { series: [ { name: "A", values: [ 3, 2, 1 ] }, { name: "B", values: [ 1, 1, 1 ] } ] }) ])
        expect(warnings).toEqual([])
        const { doc } = await chartParts("Bars")
        expect(elements(doc, "c:lvl")).toHaveLength(4)
        expect(cached(doc, "c:val")[0]).toEqual([ "3", "2", "1" ])
        expect((await workbook("Bars")).cells).toMatchObject({ B2: "3", B4: "1", C2: "1" })
    })

    it("follows series laid out in rows", async () => {
        const { part } = await chartParts("Bars")
        await rewrite(part, (doc) => {
            for (const [ i, ser ] of elements(doc, "c:ser").entries()) {
                const set = (role: string, f: string): void => {
                    (firstElement(firstElement(ser, role) as Element, "c:f") as Element).textContent = f
                }
                set("c:tx", `Sheet1!$A$${i + 2}`)
                set("c:cat", "Sheet1!$B$1:$D$1")
                set("c:val", `Sheet1!$B$${i + 2}:$D$${i + 2}`)
            }
        })
        await apply(deck, [ setData("Bars", { categories: [ "Q1", "Q2", "Q3", "Q4" ], series: [
            { name: "A", values: [ 1, 2, 3, 4 ] }, { name: "B", values: [ 4, 5, 6, 7 ] }, { name: "C", values: [ 7, 8, 9, 10 ] } ] }) ])
        const { doc } = await chartParts("Bars")
        expect(formulas(doc, "c:tx")).toEqual([ "Sheet1!$A$2", "Sheet1!$A$3", "Sheet1!$A$4" ])
        expect(formulas(doc, "c:cat")).toEqual(new Array(3).fill("Sheet1!$B$1:$E$1"))
        expect(formulas(doc, "c:val")).toEqual([ "Sheet1!$B$2:$E$2", "Sheet1!$B$3:$E$3", "Sheet1!$B$4:$E$4" ])
        expect((await workbook("Bars")).cells).toMatchObject({ B1: "Q1", E1: "Q4", A4: "C", E4: "10", C3: "5" })
    })

    it("drops a calculation chain naming an overwritten formula cell", async () => {
        const { book } = await chartParts("Bars")
        const zip = await zipOf()
        const inner = await JSZip.loadAsync(await (zip.file(book as string) as JSZip.JSZipObject).async("nodebuffer"))
        const sheet = (await (inner.file("xl/worksheets/sheet1.xml") as JSZip.JSZipObject).async("string"))
            .replace("<c r=\"B4\"><v>3</v></c>", "<c r=\"B4\"><f>B2+B3</f><v>3</v></c>")
        inner.file("xl/worksheets/sheet1.xml", sheet)
        inner.file("xl/calcChain.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\"?><calcChain xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><c r=\"B4\" i=\"1\"/></calcChain>")
        const rels = (await (inner.file("xl/_rels/workbook.xml.rels") as JSZip.JSZipObject).async("string"))
            .replace("</Relationships>", "<Relationship Id=\"rIdCalc\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain\" Target=\"calcChain.xml\"/></Relationships>")
        inner.file("xl/_rels/workbook.xml.rels", rels)
        zip.file(book as string, await inner.generateAsync({ type: "nodebuffer" }))
        writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }))
        await apply(deck, [ setData("Bars", { series: [ { name: "A", values: [ 1, 1, 1 ] }, { name: "B", values: [ 2, 2, 2 ] } ] }) ])
        const out = await JSZip.loadAsync(await ((await zipOf()).file(book as string) as JSZip.JSZipObject).async("nodebuffer"))
        expect(out.file("xl/calcChain.xml")).toBeNull()
        expect(await (out.file("xl/_rels/workbook.xml.rels") as JSZip.JSZipObject).async("string")).not.toContain("calcChain")
        expect(await (out.file("xl/worksheets/sheet1.xml") as JSZip.JSZipObject).async("string")).not.toContain("<f>")
    })

    it("keeps a workbook it cannot read or one linked from another file, with W_CHART_WORKBOOK", async () => {
        const { book, part } = await chartParts("Bars")
        const zip = await zipOf()
        zip.file(book as string, "not a workbook")
        writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }))
        const warnings = await apply(deck, [ setData("Bars", { series: [ { name: "A", values: [ 1, 1, 1 ] }, { name: "B", values: [ 2, 2, 2 ] } ] }) ])
        expect(warnings).toEqual([ expect.objectContaining({ code: "W_CHART_WORKBOOK" }) ])
        expect(cached((await chartParts("Bars")).doc, "c:val")[0]).toEqual([ "1", "1", "1" ])
        expect(await ((await zipOf()).file(book as string) as JSZip.JSZipObject).async("string")).toBe("not a workbook")
        await rewrite(relsPartOf(part), (rels) => {
            const rel = elements(rels, "Relationship").find((r) => (r.getAttribute("Type") ?? "").endsWith("/package")) as Element
            rel.setAttribute("TargetMode", "External")
            rel.setAttribute("Target", "file:///C:/data/book.xlsx")
        })
        const linked = await apply(deck, [ setData("Bars", { series: [ { name: "A", values: [ 3, 3, 3 ] }, { name: "B", values: [ 2, 2, 2 ] } ] }) ])
        expect(linked).toEqual([ expect.objectContaining({ code: "W_CHART_WORKBOOK", message: expect.stringContaining("linked") as unknown }) ])
    })
})

/**  a part of a chart's embedded workbook  */
const bookPart = async (name: string, inner: string): Promise<Document> => {
    const { book, zip } = await chartParts(name)
    const pkg = await JSZip.loadAsync(await (zip.file(book as string) as JSZip.JSZipObject).async("nodebuffer"))
    return parseXml(await (pkg.file(inner) as JSZip.JSZipObject).async("string"))
}

describe("el.set data: empty points and the workbook's leftovers", () => {
    it("takes null as an empty point: no cached point, the point count stays, the cell is emptied", async () => {
        await apply(deck, [ setData("Bars", { series: [ { name: "A", values: [ 7, null, 9 ] }, { name: "B", values: [ 1, 2, 3 ] } ] }) ])
        const { doc } = await chartParts("Bars")
        const val = firstElement(elements(doc, "c:ser")[0] as Element, "c:val") as Element
        expect(attrs(val, "c:pt", "idx")).toEqual([ "0", "2" ])
        expect(attrs(val, "c:ptCount", "val")).toEqual([ "3" ])
        const book = await workbook("Bars")
        expect(book.cells.B3).toBeUndefined()
        expect(book.cells).toMatchObject({ B2: "7", B4: "9", C3: "2" })
        expect(await readBack("Bars")).toMatchObject({ series: [ { name: "A", values: [ 7, null, 9 ] }, { name: "B" } ] })
    })

    it("writes back the data state reads of a chart with a gap", async () => {
        /*  a gap as PowerPoint writes it: the point is missing from the cache  */
        const { part } = await chartParts("Bars")
        await rewrite(part, (doc) => {
            const val = firstElement(elements(doc, "c:ser")[1] as Element, "c:val") as Element
            const pt = elements(val, "c:pt").find((p) => p.getAttribute("idx") === "1") as Element
            pt.parentNode?.removeChild(pt)
        })
        const data = await readBack("Bars") as { categories: string[], series: { name: string, values: (number | null)[] }[] }
        expect(data.series[1]?.values).toEqual([ 4, null, 6 ])
        await apply(deck, [ setData("Bars", { categories: data.categories, series: data.series }) ])
        expect(await readBack("Bars")).toEqual(data)
        expect(await failure(deck, [ { op: "el.add", slide: "0", elements: [ { type: "chart", name: "New", frame: { x: 1, y: 4, w: 3, h: 2 },
            data: { type: "bar", categories: [ "a" ], series: [ { name: "n", values: [ 1 ] } ] } } ] },
        setData("New", { series: [ { name: "n", values: [ null ] } ] }) ])).toBe("E_SCHEMA")
    })

    it("drops shared strings no cell uses any more and keeps the counts right", async () => {
        await apply(deck, [ setData("Bars", { categories: [ "H1", "H2", "H3" ], series: [ { name: "X", values: [ 1, 2, 3 ] },
            { name: "Y", values: [ 4, 5, 6 ] } ] }) ])
        const sst = await bookPart("Bars", "xl/sharedStrings.xml")
        const texts = elements(sst, "si").map((si) => elements(si, "t").map((t) => t.textContent ?? "").join(""))
        expect(texts).not.toContain("Q1")
        expect(texts).not.toContain("A")
        /*  "": the empty corner cell A1 the generator writes  */
        expect([ ...texts ].sort()).toEqual([ "", "H1", "H2", "H3", "X", "Y" ])
        const sheet = await bookPart("Bars", "xl/worksheets/sheet1.xml")
        const refs = elements(sheet, "c").filter((c) => c.getAttribute("t") === "s")
        expect(sst.documentElement?.getAttribute("count")).toBe(String(refs.length))
        expect(sst.documentElement?.getAttribute("uniqueCount")).toBe(String(texts.length))
        expect((await workbook("Bars")).cells).toMatchObject({ A2: "H1", B1: "X", C1: "Y", C4: "6" })
    })

    it("names a series without a name 'Series N' in its header cell, its table column and the chart", async () => {
        await addTable("Bars", "A1:C4", [ "Column1", "A", "B" ])
        await apply(deck, [ setData("Bars", { series: [ { name: "A", values: [ 1, 2, 3 ] }, { name: "", values: [ 4, 5, 6 ] } ] }) ])
        const book = await workbook("Bars")
        expect(book.cells.C1).toBe("Series 2")
        const table = await bookPart("Bars", "xl/tables/table1.xml")
        expect(attrs(table.documentElement as Element, "tableColumn", "name")[2]).toBe("Series 2")
        expect(await readBack("Bars")).toMatchObject({ series: [ { name: "A" }, { name: "Series 2" } ] })
    })
})
