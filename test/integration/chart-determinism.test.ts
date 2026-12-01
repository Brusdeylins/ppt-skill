/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: chart output is deterministic. PptxGenJS gives a marker
**  (line, radar, scatter) or a pie/doughnut slice beyond its colour list
**  a random colour; pptc passes the colour cycle repeated to cover every
**  series and category, so a marker takes its series' colour and a slice
**  the colour of its place in the cycle. A 10-series chart built twice
**  is byte-identical (chart part, workbook entries); no chart type pptc
**  generates calls `Math.random` in the generator; and every
**  `Math.random` of the bundled generator code is one of the known sites
**  (a new one in a PptxGenJS update fails here until it is checked).
*/

import { afterEach, describe, expect, it, vi } from "vitest"
import { readFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import JSZip from "jszip"
import type { Document, Element } from "@xmldom/xmldom"
import { relTargets, relsPartOf } from "../../src/engine/parts.js"
import { NS_R, elements, firstElement, parseXml } from "../../src/engine/xml.js"
import { apply, freshDeck, stateOf } from "../util/elements.js"

const here = path.dirname(fileURLToPath(import.meta.url))
const ROOT = path.join(here, "..", "..")

/**  n values of a series  */
const values = (n: number, k: number): number[] => Array.from({ length: n }, (_, i) => (i * 7 + k * 3) % 11 + 1)

/**  a chart of a type with ten series (or one series of twelve slices)  */
const chart = (type: string): Record<string, unknown> => {
    if (type === "pie" || type === "doughnut")
        return { type, categories: Array.from({ length: 12 }, (_, i) => `c${i}`), series: [ { name: "P", values: values(12, 0) } ] }
    if (type === "scatter" || type === "bubble")
        return { type, series: Array.from({ length: 10 }, (_, k) => ({ name: `S${k}`, x: [ 1, 2, 3 ], y: values(3, k),
            ...type === "bubble" && { size: [ 1, 2, 3 ] } })) }
    return { type, categories: [ "a", "b", "c" ], series: Array.from({ length: 10 }, (_, k) => ({ name: `S${k}`, values: values(3, k) })) }
}

/**  the chart part and the workbook entries (creation times masked) of
     the chart on the last slide  */
const chartBytes = async (deck: string): Promise<{ chart: Buffer, book: string[] }> => {
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const slide = (await stateOf(deck)).slides.at(-1) as { part: string }
    const doc = parseXml(await (zip.file(slide.part) as JSZip.JSZipObject).async("string"))
    const rid = firstElement(doc, "c:chart")?.getAttributeNS(NS_R, "id")
    const rels = relTargets(slide.part, parseXml(await (zip.file(relsPartOf(slide.part)) as JSZip.JSZipObject).async("string")))
    const part = rels.find((r) => r.id === rid)?.target as string
    const chartRels = relTargets(part, parseXml(await (zip.file(relsPartOf(part)) as JSZip.JSZipObject).async("string")))
    const inner = await JSZip.loadAsync(await (zip.file(chartRels.find((r) => r.kind === "package")?.target as string) as JSZip.JSZipObject)
        .async("nodebuffer"))
    const book: string[] = []
    for (const f of Object.keys(inner.files).filter((n) => !n.endsWith("/")).sort())
        book.push(`${f}:${(await (inner.file(f) as JSZip.JSZipObject).async("string")).replace(/(<dcterms:(?:created|modified)[^>]*>)[^<]*/g, "$1")}`)
    return { chart: await (zip.file(part) as JSZip.JSZipObject).async("nodebuffer"), book }
}

/**  the fill colour of an element's shape properties  */
const fillOf = (spPr: Element | null): string | null =>
    spPr === null ? null : firstElement(firstElement(spPr, "a:solidFill") ?? spPr, "a:srgbClr")?.getAttribute("val")
        ?? firstElement(firstElement(spPr, "a:solidFill") ?? spPr, "a:schemeClr")?.getAttribute("val") ?? null

/**  the line colour of a series' shape properties  */
const lineOf = (ser: Element): string | null => {
    const ln = firstElement(firstElement(ser, "c:spPr") as Element, "a:ln")
    return ln === null ? null : fillOf(ln)
}

afterEach(() => {
    vi.restoreAllMocks()
})

describe("deterministic charts", () => {
    it("builds a 10-series lineMarkers chart twice byte for byte, each marker in its series' colour", async () => {
        const build = async (name: string): Promise<{ chart: Buffer, book: string[] }> => {
            const deck = await freshDeck(name)
            await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "el.add", slide: "0", elements: [
                { type: "chart", name: "Lines", frame: { x: 1, y: 1, w: 8, h: 5 }, data: chart("lineMarkers") } ] } ])
            return await chartBytes(deck)
        }
        const a = await build("chart-determinism-a.pptx")
        const b = await build("chart-determinism-b.pptx")
        expect(a.chart.equals(b.chart)).toBe(true)
        expect(a.book).toEqual(b.book)
        const doc: Document = parseXml(a.chart.toString("utf8"))
        const series = elements(doc, "c:ser")
        expect(series).toHaveLength(10)
        const cycle = [ "4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646" ]
        for (const [ k, ser ] of series.entries()) {
            expect(lineOf(ser), `series ${k}`).toBe(cycle[k % cycle.length])
            expect(fillOf(firstElement(firstElement(ser, "c:marker") as Element, "c:spPr")), `marker ${k}`).toBe(cycle[k % cycle.length])
        }
    })

    it("takes the payload's theme colours in series order for markers and pie slices", async () => {
        const deck = await freshDeck("chart-determinism-theme.pptx")
        const colors = [ "accent1", "accent2", "accent3" ]
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "el.add", slide: "0", elements: [
            { type: "chart", name: "Lines", frame: { x: 0.5, y: 0.5, w: 6, h: 4 }, data: { ...chart("lineMarkers"), colors } },
            { type: "chart", name: "Pie", frame: { x: 7, y: 0.5, w: 5, h: 4 }, data: { ...chart("pie"), colors } } ] } ])
        const zip = await JSZip.loadAsync(readFileSync(deck))
        const parts = Object.keys(zip.files).filter((f) => /^ppt\/charts\/chart\d+\.xml$/.test(f))
        const docs = await Promise.all(parts.map(async (p) => parseXml(await (zip.file(p) as JSZip.JSZipObject).async("string"))))
        const lines = docs.find((d) => firstElement(d, "c:lineChart") !== null) as Document
        const pie = docs.find((d) => firstElement(d, "c:pieChart") !== null) as Document
        expect(elements(lines, "c:marker").filter((m) => firstElement(m, "c:spPr") !== null)
            .map((m) => fillOf(firstElement(m, "c:spPr")))).toEqual(Array.from({ length: 10 }, (_, k) => colors[k % 3]))
        expect(elements(pie, "c:dPt").map((p) => fillOf(firstElement(p, "c:spPr")))).toEqual(Array.from({ length: 12 }, (_, k) => colors[k % 3]))
    })

    it("never lets the generator call Math.random, for any chart type", async () => {
        const deck = await freshDeck("chart-determinism-random.pptx")
        const types = [ "bar", "barStacked", "column", "columnStacked", "line", "lineMarkers", "pie", "doughnut", "area", "areaStacked",
            "radar", "scatter", "bubble" ]
        const callers: string[] = []
        const random = Math.random.bind(Math)
        vi.spyOn(Math, "random").mockImplementation(() => {
            const stack = new Error("random").stack ?? ""
            if (/pptxgen/i.test(stack))
                callers.push(stack.split("\n").slice(1, 4).join(" | "))
            return random()
        })
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "el.add", slide: "0", elements: types.map((type, i) =>
            ({ type: "chart", name: `C${i}`, frame: { x: 0.3 + (i % 5) * 2.6, y: 0.3 + Math.floor(i / 5) * 2.4, w: 2.4, h: 2.2 },
                data: { ...chart(type), ...[ "line", "lineMarkers", "scatter" ].includes(type) && { labels: { value: true } } } })) } ])
        expect(callers).toEqual([])
    })

    it("knows every Math.random of the generator code pptc bundles", () => {
        /*  the ESM build pptc bundles: getUuid (sections and scatter label
            fields, which pptc never asks for) and the three colour
            fallbacks beyond the colour list (never reached: the cycle
            covers every series and category)  */
        const code = readFileSync(path.join(ROOT, "node_modules", "pptxgenjs", "dist", "pptxgen.es.js"), "utf8")
        const sites = code.split("\n").filter((line) => line.includes("Math.random")).map((line) => line.trim())
        expect(sites).toHaveLength(4)
        expect(sites[0]).toBe("const r = (Math.random() * 16) | 0;")
        for (const site of sites.slice(1))
            expect(site).toMatch(/opts\.chartColors\[(obj\._dataIndex|idx) \+ 1 > opts\.chartColors\.length \? Math\.floor\(Math\.random\(\) \* opts\.chartColors\.length\) : (obj\._dataIndex|idx)\]/)
        expect([ ...code.matchAll(/getUuid\(/g) ].length).toBe(5)
    })
})
