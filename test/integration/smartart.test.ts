/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: SmartArt text -- `state` lists a SmartArt graphic's layout
**  and nodes (text, level); text.replace changes the node texts in the
**  data part and the drawing cache alike (counted, the slide touched
**  for a match in the SmartArt alone), leaves a graphic an earlier op
**  removed, and works on a copy's own parts; the content guard lets only
**  the runs of the parts change and keeps every drawing shape on its
**  node's text.
*/

import { describe, expect, it } from "vitest"
import { readFileSync } from "node:fs"
import JSZip from "jszip"
import { verifyContent } from "../../src/engine/guard.js"
import { applyResult, freshDeck, stateOf } from "../util/elements.js"
import { craftSmartArt } from "../util/smartart.js"

const NODES = [ { text: "Alpha", level: 0 }, { text: "Alpha detail", level: 1 }, { text: "Beta", level: 0 }, { text: "Gamma", level: 0 } ]

/**  the replacements of an apply per op: op index and count  */
const counts = (result: Awaited<ReturnType<typeof applyResult>>): number[][] =>
    (result.result.replacements as { op: number, count: number }[]).map((r) => [ r.op, r.count ])

/**  the texts of the drawing shapes of a deck's SmartArt part  */
const drawingTexts = async (deck: string, part: string): Promise<string[]> => {
    const xml = await ((await JSZip.loadAsync(readFileSync(deck))).file(part) as JSZip.JSZipObject).async("string")
    return [ ...xml.matchAll(/<dsp:txBody>(.*?)<\/dsp:txBody>/g) ].map((m) => [ ...(m[1] as string).matchAll(/<a:t>([^<]*)<\/a:t>/g) ]
        .map((t) => t[1]).join(""))
}

describe("SmartArt text", () => {
    it("state lists the nodes, text.replace changes data and drawing alike", async () => {
        const deck = await freshDeck("smartart.pptx")
        await applyResult(deck, [ { op: "slide.add", layout: "Title Only", placeholders: { title: { text: "Ablauf" } } },
            { op: "slide.add", layout: "Title Only", placeholders: { title: { text: "Zwei" } } } ])
        await craftSmartArt(deck, 0, "Diagramm 1", NODES)
        const shape = (await stateOf(deck)).slides[0]?.shapes.find((s) => s.name === "Diagramm 1")
        expect(shape?.type).toBe("other")
        expect(shape?.text).toBeNull()
        expect(shape?.smartArt).toEqual({ layout: "default", nodes: NODES })

        /*  a match in the SmartArt alone touches the slide  */
        const result = await applyResult(deck, [ { op: "text.replace", find: "alpha", replace: "Omega" } ])
        expect(result.warnings.filter((w) => w.code === "W_REPLACE_SKIPPED")).toEqual([])
        expect(counts(result)).toEqual([ [ 0, 2 ] ])
        expect((await stateOf(deck)).slides[0]?.shapes.find((s) => s.name === "Diagramm 1")?.smartArt?.nodes.map((n) => n.text))
            .toEqual([ "Omega", "Omega detail", "Beta", "Gamma" ])
        expect(await drawingTexts(deck, "ppt/diagrams/drawing1.xml")).toEqual([ "Omega", "Omega detail", "Beta", "Gamma" ])

        /*  whole words and case; with the slide's own text  */
        const again = await applyResult(deck, [ { op: "text.replace", find: "Beta", replace: "Zwei", wholeWord: true, matchCase: true },
            { op: "text.replace", find: "Omega det", replace: "x", wholeWord: true } ])
        expect(counts(again)).toEqual([ [ 0, 1 ], [ 1, 0 ] ])
        expect(await drawingTexts(deck, "ppt/diagrams/drawing1.xml")).toEqual([ "Omega", "Omega detail", "Zwei", "Gamma" ])
    })

    it("leaves a graphic an earlier op removed; a copy's own parts change", async () => {
        const deck = await freshDeck("smartart-copy.pptx")
        await applyResult(deck, [ { op: "slide.add", layout: "Title Only", placeholders: { title: { text: "Eins" } } } ])
        await craftSmartArt(deck, 0, "Diagramm 1", NODES)
        await applyResult(deck, [ { op: "slide.copy", slide: "0" } ])
        await applyResult(deck, [ { op: "text.replace", find: "Gamma", replace: "Delta", slide: "1" } ])
        const state = await stateOf(deck)
        const nodes = (i: number): string[] | undefined =>
            state.slides[i]?.shapes.find((s) => s.name === "Diagramm 1")?.smartArt?.nodes.map((n) => n.text)
        expect(nodes(0)).toEqual([ "Alpha", "Alpha detail", "Beta", "Gamma" ])
        expect(nodes(1)).toEqual([ "Alpha", "Alpha detail", "Beta", "Delta" ])
        const removed = await applyResult(deck, [ { op: "el.rm", slide: "0", name: "Diagramm 1" },
            { op: "text.replace", find: "Alpha", replace: "x", slide: "0" } ])
        expect(counts(removed)).toEqual([ [ 1, 0 ] ])
        expect(removed.warnings.filter((w) => w.code === "W_REPLACE_SKIPPED")).toEqual([])
    })

    it("the content guard lets only the runs change and keeps the drawing on its nodes", async () => {
        const deck = await freshDeck("smartart-guard.pptx")
        await applyResult(deck, [ { op: "slide.add", layout: "Title Only" } ])
        await craftSmartArt(deck, 0, "Diagramm 1", NODES)
        const part = (await stateOf(deck)).slides[0]?.part as string
        const before = await JSZip.loadAsync(readFileSync(deck))
        const edited = async (file: string, edit: (x: string) => string): Promise<JSZip> => {
            const zip = await JSZip.loadAsync(readFileSync(deck))
            zip.file(file, edit(await (zip.file(file) as JSZip.JSZipObject).async("string")))
            return await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" }))
        }
        const exp = (diagrams?: string[]): Parameters<typeof verifyContent>[2] =>
            [ { source: part, label: "#0", notes: false, assets: "same", ...diagrams !== undefined && { diagrams } } ]
        const both = await edited("ppt/diagrams/data1.xml", (x) => x.replace(">Beta<", ">Neu<"))
        both.file("ppt/diagrams/drawing1.xml", (await (both.file("ppt/diagrams/drawing1.xml") as JSZip.JSZipObject).async("string"))
            .replace(">Beta<", ">Neu<"))
        const ids = [ "rIdSa1data", "rIdSa1drawing" ]
        expect((await verifyContent(before, both, exp(ids))).blocked).toEqual([])
        expect((await verifyContent(before, both, exp())).blocked.join(" ")).toMatch(/would change/)

        /*  only the data: the drawing no longer shows its node  */
        const data = await edited("ppt/diagrams/data1.xml", (x) => x.replace(">Beta<", ">Neu<"))
        expect((await verifyContent(before, data, exp(ids))).blocked.join(" ")).toMatch(/drawing shape .* no longer show its node's text/)

        /*  more than the runs  */
        const shape = await edited("ppt/diagrams/drawing1.xml", (x) => x.replace("prst=\"rect\"", "prst=\"ellipse\""))
        expect((await verifyContent(before, shape, exp(ids))).blocked.join(" ")).toMatch(/would change/)
    })
})
