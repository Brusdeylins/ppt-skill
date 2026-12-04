/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: the animation ops. anim.add and anim.set append effects
**  in op order and `state --level full` reads them back in the form
**  anim.set takes (the round trip); a timeline another program wrote
**  keeps every effect byte for byte, pptc's click groups follow it;
**  anim.set replace and anim.clear remove whole sequences or one
**  element's effects; triggers start interactive sequences; targets are
**  names, group paths, paragraphs and chart series; el.rm, slide.copy and
**  renames keep the animations consistent; unknown effects and targets
**  fail at plan time; W_ANIM_STATIC flags an exit effect over text; text
**  or chart data that shrinks takes the effects on the parts it lost
**  along (W_ANIM_DROPPED, naming an effect that starts on click once the
**  first effect of its click goes); the timing guard and the verify
**  rules catch what the plan did not ask for.
*/

import { beforeEach, describe, expect, it } from "vitest"
import { readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import JSZip from "jszip"
import type { Document, Element } from "@xmldom/xmldom"
import { changedTiming, verifyContent } from "../../src/engine/guard.js"
import { verifyFile } from "../../src/engine/verify.js"
import { readTiming } from "../../src/engine/timing.js"
import { elements, serializeElement } from "../../src/engine/xml.js"
import type { AnimStepInfo, SlideAnimations } from "../../src/core/model.js"
import { executeOps } from "../../src/commands/apply.js"
import { OPTS, apply, applyResult, craftSlide, failure, freshDeck, slideDoc, stateOf } from "../util/elements.js"

let deck: string

/**  the animations of a slide as state reads them  */
const animsOf = async (index: number): Promise<SlideAnimations | undefined> => (await stateOf(deck)).slides[index]?.animations

/**  a step's target name without the generated suffix  */
const bare = (step: AnimStepInfo): unknown => JSON.parse(JSON.stringify(step.target).replace(/-[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}/g, ""))

/**  a slide's XML  */
const slideOf = async (index: number): Promise<Document> => await slideDoc(deck, index)

/**  the `p:cNvPr` of a shape by its name's prefix  */
const firstShape = (doc: Document, name: string): Element | undefined =>
    elements(doc, "p:cNvPr").find((c) => (c.getAttribute("name") ?? "").startsWith(`${name}-`))

/**  the timing of a slide as text  */
const timingText = (doc: Document): string => {
    const t = elements(doc, "p:timing")[0]
    return t === undefined ? "" : serializeElement(t as Element)
}

/**  the warnings of one code  */
const codes = (warnings: unknown[], code: string): { code: string, message: string }[] =>
    (warnings as { code: string, message: string }[]).filter((w) => w.code === code)

/**  a slide "Bühne" with a title, a box A, a text T of three paragraphs,
     a button and a chart, plus a plain second slide  */
beforeEach(async () => {
    deck = await freshDeck(`anim-ops-${Math.random().toString(36).slice(2)}.pptx`)
    await apply(deck, [
        { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "Bühne" } }, ref: "s" },
        { op: "el.add", slide: "$s", elements: [
            { type: "shape", shape: "rect", name: "A", frame: { x: 1, y: 2, w: 2, h: 1 }, text: "A" },
            { type: "textbox", name: "T", frame: { x: 4, y: 2, w: 4, h: 2 }, text: "eins\nzwei\ndrei" },
            { type: "shape", shape: "ellipse", name: "Knopf", frame: { x: 9, y: 5.5, w: 1, h: 1 }, text: "Los" },
            { type: "chart", name: "C", frame: { x: 1, y: 4, w: 4, h: 2.5 },
                data: { type: "column", categories: [ "a", "b" ], series: [ { name: "s1", values: [ 1, 2 ] }, { name: "s2", values: [ 3, 4 ] } ] } }
        ] },
        { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "Ruhig" } } }
    ])
})

describe("anim.add and anim.set", () => {
    it("append effects in op order and read back in the form anim.set takes", async () => {
        await apply(deck, [
            { op: "anim.add", slide: "0", target: "A", type: "entrance", effect: "fly", dir: "left" },
            { op: "anim.set", slide: "0", mode: "append", steps: [
                { target: { el: "T", paragraph: "each" }, type: "entrance", effect: "wipe", dir: "left", start: "after", duration: 0.75 },
                { target: "A", type: "emphasis", effect: "growShrink", amount: 120, start: "with", delay: 0.5 },
                { target: { el: "C", series: 1 }, type: "entrance", effect: "fade" },
                { target: "A", type: "emphasis", effect: "changeFillColor", color: "accent3", repeat: 2, autoReverse: true },
                { target: "A", type: "path", effect: "lineRight", path: "M 0 0 L 0.2 0.1 E", rewind: true },
                { target: { el: "T", paragraph: [ 1, 2 ] }, type: "exit", effect: "fade" }
            ] }
        ])
        const anims = await animsOf(0)
        expect(anims?.triggers).toEqual([])
        expect(anims?.main.map((s) => ({ ...s, target: bare(s) }))).toEqual([
            { target: "A", type: "entrance", effect: "fly", dir: "left", start: "click", duration: 0.5 },
            { target: { el: "T", paragraph: "each" }, type: "entrance", effect: "wipe", dir: "left", start: "after", duration: 0.75 },
            { target: "A", type: "emphasis", effect: "growShrink", start: "with", duration: 2, delay: 0.5, amount: 120 },
            { target: { el: "C", series: 1 }, type: "entrance", effect: "fade", start: "click", duration: 0.5 },
            { target: "A", type: "emphasis", effect: "changeFillColor", start: "click", duration: 2, repeat: 2, autoReverse: true,
                color: "accent3" },
            { target: "A", type: "path", effect: "lineRight", start: "click", duration: 2, rewind: true, path: "M 0 0 L 0.2 0.1 E" },
            { target: { el: "T", paragraph: [ 1, 2 ] }, type: "exit", effect: "fade", start: "click", duration: 0.5 }
        ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("writes a paragraph range as one effect per paragraph, the others with the first (PowerPoint's build by paragraph)", async () => {
        await apply(deck, [ { op: "anim.add", slide: "0", target: { el: "T", paragraph: [ 1, 2 ] }, type: "entrance", effect: "fade",
            start: "after" } ])
        const timing = timingText(await slideDoc(deck, 0))
        expect([ ...timing.matchAll(/<p:pRg st="(\d+)" end="(\d+)"\/>/g) ].map((m) => `${m[1]}-${m[2]}`)).toEqual([ "1-1", "1-1", "2-2", "2-2" ])
        expect([ ...timing.matchAll(/nodeType="(\w+)"/g) ].map((m) => m[1]).filter((t) => t?.endsWith("Effect") === true)).toEqual([ "afterEffect", "withEffect" ])
        expect((await animsOf(0))?.main.map((s) => s.target)).toMatchObject([ { paragraph: [ 1, 2 ] } ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("round-trips: the state's steps written by anim.set replace give the same timing", async () => {
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "append", steps: [
            { target: "A", type: "entrance", effect: "zoom", dir: "out" },
            { target: { el: "T", paragraph: "each" }, type: "entrance", effect: "fade", start: "with" },
            { target: "Knopf", type: "exit", effect: "wipe", dir: "top", start: "after", delay: 1 }
        ] } ])
        const before = timingText(await slideDoc(deck, 0))
        const anims = await animsOf(0) as SlideAnimations
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "replace", steps: anims.main } ])
        expect(timingText(await slideDoc(deck, 0))).toBe(before)
        expect(await animsOf(0)).toEqual(anims)
    })

    it("round-trips the step fields: repeat (indefinite too), rewind, autoReverse, duration, delay, colour, amount, path", async () => {
        const steps = [
            { target: "A", type: "emphasis", effect: "spin", start: "click", duration: 1.5, repeat: "indefinite", amount: 180 },
            { target: "A", type: "emphasis", effect: "changeFillColor", start: "with", duration: 2, delay: 0.25, repeat: 3, autoReverse: true,
                color: "accent3" },
            { target: "Knopf", type: "path", effect: "lineRight", start: "after", duration: 2, repeat: 2.5, rewind: true, path: "M 0 0 L 0.3 0 E" },
            { target: "T", type: "exit", effect: "fade", start: "click", duration: 0.5, rewind: true }
        ]
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "replace", steps } ])
        const before = timingText(await slideDoc(deck, 0))
        expect([ ...before.matchAll(/repeatCount="(\w+)"/g) ].map((m) => m[1])).toEqual([ "indefinite", "3000", "2500" ])
        const anims = await animsOf(0) as SlideAnimations
        expect(anims.main.map((s) => ({ ...s, target: bare(s) }))).toEqual(steps)
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "replace", steps: anims.main } ])
        expect(timingText(await slideDoc(deck, 0))).toBe(before)
        expect(await animsOf(0)).toEqual(anims)
    })

    it("keeps the effects of an element added where one was removed in the same document (no id of a removed shape reused)", async () => {
        /*  the chart is the top-most element: its id would be the next one  */
        const idOf = async (name: string): Promise<string> => (firstShape(await slideOf(0), name)?.getAttribute("id") ?? "")
        const gone = await idOf("C")
        await apply(deck, [ { op: "el.rm", slide: "0", name: "C" },
            { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "Neu", frame: { x: 1, y: 4, w: 2, h: 1 }, fill: "accent1" } ] },
            { op: "anim.add", slide: "0", target: "Neu", type: "entrance", effect: "fade" } ])
        expect((await animsOf(0))?.main.map(bare)).toEqual([ "Neu" ])
        expect(await idOf("Neu")).not.toBe(gone)
        expect(await verifyFile(deck)).toEqual([])
    })

    it("keeps the effects of a placeholder a layout change creates where one was removed in the same document", async () => {
        const ids = async (): Promise<Map<string, string>> => new Map(elements(await slideOf(1), "p:cNvPr")
            .map((c) => [ c.getAttribute("name") ?? "", c.getAttribute("id") ?? "" ]))
        /*  without its footer band, the empty body is the top-most shape  */
        await apply(deck, [ "Date Placeholder 3", "Footer Placeholder 4", "Slide Number Placeholder 5" ]
            .map((name) => ({ op: "el.rm", slide: "1", name })))
        const body = (await ids()).get("PptcPh-1")
        expect([ ...(await ids()).values() ].map(Number).every((id) => id <= Number(body))).toBe(true)
        /*  the first layout change removes it, the second creates two
            placeholders: neither takes its id  */
        await apply(deck, [ { op: "slide.fill", slide: "1", layout: "Title Only" }, { op: "slide.fill", slide: "1", layout: "TWO_COLUMN" },
            { op: "anim.add", slide: "1", target: "PptcPh-1", type: "entrance", effect: "fade" },
            { op: "anim.add", slide: "1", target: "PptcPh-2", type: "entrance", effect: "fade" } ])
        expect((await animsOf(1))?.main.map(bare)).toEqual([ "PptcPh-1", "PptcPh-2" ])
        expect([ (await ids()).get("PptcPh-1"), (await ids()).get("PptcPh-2") ]).not.toContain(body)
        expect(await verifyFile(deck)).toEqual([])
    })

    it("gives the footer band's copy no id the document removed, nor the one of the placeholder it replaces", async () => {
        const ids = async (): Promise<Map<string, string>> => new Map(elements(await slideOf(1), "p:cNvPr")
            .map((c) => [ c.getAttribute("name") ?? "", c.getAttribute("id") ?? "" ]))
        await apply(deck, [ { op: "el.add", slide: "1", elements: [ { type: "shape", shape: "rect", name: "Oben",
            frame: { x: 1, y: 4, w: 2, h: 1 } } ] } ])
        const before = await ids()
        const top = [ ...before ].find(([ name ]) => name.startsWith("Oben-"))?.[1]
        await apply(deck, [ { op: "el.rm", slide: "1", name: "Oben" }, { op: "slide.fill", slide: "1", footer: "Fuß" },
            { op: "slide.fill", slide: "1", slideNumber: true } ])
        const after = await ids()
        for (const band of [ "Footer Placeholder 4", "Slide Number Placeholder 5" ])
            expect([ top, before.get(band) ], band).not.toContain(after.get(band))
        expect(await verifyFile(deck)).toEqual([])
    })

    it("starts an interactive sequence on a click of its trigger element", async () => {
        await apply(deck, [
            { op: "anim.add", slide: "0", target: "A", type: "entrance", effect: "appear" },
            { op: "anim.add", slide: "0", on: { click: "Knopf" }, target: "T", type: "emphasis", effect: "spin" },
            { op: "anim.add", slide: "0", on: { click: "Knopf" }, target: "A", type: "exit", effect: "fade" }
        ])
        const anims = await animsOf(0) as SlideAnimations
        expect(anims.main).toHaveLength(1)
        expect(anims.triggers.map((t) => [ String(t.click).replace(/-.*/, ""), t.steps.map((s) => s.effect) ]))
            .toEqual([ [ "Knopf", [ "spin", "fade" ] ] ])
        /*  clearing the trigger's sequence keeps the main one  */
        await apply(deck, [ { op: "anim.clear", slide: "0", on: { click: "Knopf" } } ])
        expect((await animsOf(0))?.triggers).toEqual([])
        expect((await animsOf(0))?.main).toHaveLength(1)
    })

    it("animates elements added in the same document, also on a copied slide", async () => {
        await apply(deck, [
            { op: "slide.add", layout: "DEFAULT", ref: "n" },
            { op: "el.add", slide: "$n", elements: [ { type: "shape", shape: "rect", name: "Neu", frame: { x: 1, y: 1, w: 1, h: 1 } } ] },
            { op: "anim.add", slide: "$n", target: "Neu", type: "entrance", effect: "fade" },
            { op: "slide.copy", slide: "$n", ref: "k" },
            { op: "anim.add", slide: "$k", target: "Neu", type: "exit", effect: "fade" }
        ])
        const state = await stateOf(deck)
        expect(state.slides[2]?.animations?.main.map((s) => s.type)).toEqual([ "entrance" ])
        expect(state.slides[3]?.animations?.main.map((s) => s.type)).toEqual([ "entrance", "exit" ])
    })
})

describe("existing timelines", () => {
    it("keep every effect byte for byte; pptc's click groups follow", async () => {
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "append", steps: [
            { target: "A", type: "entrance", effect: "fade" }, { target: "T", type: "entrance", effect: "fly", start: "after" } ] } ])
        /*  the timing as another program left it  */
        const foreign = await slideDoc(deck, 0)
        const effects = elements(foreign, "p:par").filter((p) => elements(p, "p:cTn")[0]?.hasAttribute("presetClass") === true)
            .map((p) => serializeElement(p))
        await apply(deck, [ { op: "anim.add", slide: "0", target: "Knopf", type: "entrance", effect: "zoom", start: "with" },
            { op: "anim.add", slide: "0", target: "Knopf", type: "exit", effect: "fade" } ])
        const after = await slideDoc(deck, 0)
        const now = elements(after, "p:par").filter((p) => elements(p, "p:cTn")[0]?.hasAttribute("presetClass") === true)
            .map((p) => serializeElement(p))
        expect(now.slice(0, 2)).toEqual(effects)
        expect(readTiming(after).main.map((e) => [ e.spec?.ref.effect, e.start ])).toEqual([ [ "fade", "click" ], [ "fly", "after" ],
            [ "zoom", "with" ], [ "fade", "click" ] ])
    })

    it("lose effects only as an op says: replace, clear by element, el.rm", async () => {
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "append", steps: [
            { target: "A", type: "entrance", effect: "fade" }, { target: "T", type: "entrance", effect: "fade" },
            { target: "Knopf", type: "entrance", effect: "fade" } ] } ])
        await apply(deck, [ { op: "anim.clear", slide: "0", target: "T" } ])
        expect((await animsOf(0))?.main.map((s) => String(s.target).replace(/-.*/, ""))).toEqual([ "A", "Knopf" ])
        await apply(deck, [ { op: "el.rm", slide: "0", name: "A" } ])
        expect((await animsOf(0))?.main.map((s) => String(s.target).replace(/-.*/, ""))).toEqual([ "Knopf" ])
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "replace", steps: [ { target: "T", type: "emphasis", effect: "spin" } ] } ])
        expect((await animsOf(0))?.main.map((s) => s.effect)).toEqual([ "spin" ])
        await apply(deck, [ { op: "anim.clear", slide: "0" } ])
        expect(await animsOf(0)).toBeUndefined()
        expect(elements(await slideDoc(deck, 0), "p:timing")).toHaveLength(0)
    })

    it("let an effect's sound go with it", async () => {
        await apply(deck, [ { op: "anim.add", slide: "0", target: "A", type: "entrance", effect: "fade" },
            { op: "anim.add", slide: "0", target: "T", type: "entrance", effect: "fade" } ])
        const part = (await stateOf(deck)).slides[0]?.part as string
        const zip = await JSZip.loadAsync(readFileSync(deck))
        const rels = `ppt/slides/_rels/${path.posix.basename(part)}.rels`
        zip.file("ppt/media/klick.wav", Buffer.from("RIFF0000WAVEfmt "))
        zip.file("[Content_Types].xml", (await zip.file("[Content_Types].xml")?.async("string") ?? "")
            .replace("<Default ", "<Default Extension=\"wav\" ContentType=\"audio/wav\"/><Default "))
        zip.file(rels, (await zip.file(rels)?.async("string") ?? "").replace("</Relationships>",
            "<Relationship Id=\"rIdSnd\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio\" "
            + "Target=\"../media/klick.wav\"/></Relationships>"))
        const audio = "<p:audio><p:cMediaNode vol=\"80000\"><p:cTn id=\"90\" fill=\"hold\" display=\"0\"><p:stCondLst><p:cond delay=\"0\"/>"
            + "</p:stCondLst></p:cTn><p:tgtEl><p:sndTgt r:embed=\"rIdSnd\" name=\"klick.wav\"/></p:tgtEl></p:cMediaNode></p:audio>"
        zip.file(part, (await zip.file(part)?.async("string") ?? "").replace("</p:animEffect>", `</p:animEffect>${audio}`))
        writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
        expect(await verifyFile(deck)).toEqual([])
        await apply(deck, [ { op: "anim.clear", slide: "0", target: "A" } ])
        const after = await JSZip.loadAsync(readFileSync(deck))
        expect(await after.file(rels)?.async("string")).not.toContain("rIdSnd")
        expect(after.file("ppt/media/klick.wav")).toBeNull()
        expect((await animsOf(0))?.main.map((st) => String(st.target).replace(/-.*/, ""))).toEqual([ "T" ])
    })

    it("follow renames, group paths and removals planned in the same document", async () => {
        await apply(deck, [
            { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "Weg", frame: { x: 10, y: 1, w: 1, h: 1 } } ] },
            { op: "anim.add", slide: "0", target: "Weg", type: "entrance", effect: "fade" },
            { op: "anim.add", slide: "0", on: { click: "Weg" }, target: "A", type: "entrance", effect: "fade" },
            { op: "el.rm", slide: "0", name: "Weg" },
            { op: "el.set", slide: "0", name: "A", rename: "Alpha" },
            { op: "anim.add", slide: "0", target: "Alpha", type: "emphasis", effect: "teeter" }
        ])
        const anims = await animsOf(0) as SlideAnimations
        expect(anims.main.map((s) => [ s.target, s.effect ])).toEqual([ [ "Alpha", "teeter" ] ])
        expect(anims.triggers).toEqual([])
    })

    it("follow a layout change: a kept placeholder keeps its effect, a removed one takes it along", async () => {
        await apply(deck, [
            { op: "anim.add", slide: "1", target: "PptcPh-0", type: "entrance", effect: "fade" },
            { op: "anim.add", slide: "1", target: "PptcPh-1", type: "entrance", effect: "wipe" },
            { op: "slide.fill", slide: "1", layout: "DEFAULT" },
            { op: "anim.add", slide: "1", target: "PptcPh-0", type: "emphasis", effect: "teeter" }
        ])
        expect((await animsOf(1))?.main.map((s) => [ s.target, s.effect ])).toEqual([ [ "PptcPh-0", "fade" ], [ "PptcPh-0", "teeter" ] ])
    })

    it("animate a group's child by its path and a glued connector", async () => {
        await craftSlide(deck, 1, (xml) => xml.replace("</p:spTree>", "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"80\" name=\"G\"/><p:cNvGrpSpPr/>"
            + "<p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"914400\"/><a:chOff x=\"0\" y=\"0\"/>"
            + "<a:chExt cx=\"914400\" cy=\"914400\"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id=\"81\" name=\"Kind\"/><p:cNvSpPr/><p:nvPr/>"
            + "</p:nvSpPr><p:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"457200\" cy=\"457200\"/></a:xfrm><a:prstGeom prst=\"rect\">"
            + "<a:avLst/></a:prstGeom></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id=\"82\" name=\"Kind2\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>"
            + "<p:spPr><a:xfrm><a:off x=\"457200\" y=\"457200\"/><a:ext cx=\"457200\" cy=\"457200\"/></a:xfrm><a:prstGeom prst=\"rect\">"
            + "<a:avLst/></a:prstGeom></p:spPr></p:sp></p:grpSp></p:spTree>"))
        await apply(deck, [
            { op: "el.add", slide: "1", elements: [ { type: "shape", shape: "rect", name: "Z", frame: { x: 6, y: 3, w: 1, h: 1 } },
                { type: "connector", name: "L", from: { el: [ "G", "Kind2" ] }, to: { el: "Z" } } ] },
            { op: "anim.add", slide: "1", target: [ "G", "Kind" ], type: "entrance", effect: "fade" },
            { op: "anim.add", slide: "1", target: "L", type: "entrance", effect: "wipe", dir: "left", start: "after" }
        ])
        const anims = await animsOf(1) as SlideAnimations
        expect(anims.main.map(bare)).toEqual([ [ "G", "Kind" ], "L" ])
    })
})

describe("plan-time checks", () => {
    it("reject unknown effects, options, parameters and targets with the valid values", async () => {
        const add = (step: Record<string, unknown>): Promise<string | null> =>
            failure(deck, [ { op: "anim.add", slide: "0", target: "A", type: "entrance", effect: "fade", ...step } ])
        expect(await add({ effect: "sparkle" })).toBe("E_SCHEMA")
        expect(await add({ effect: "fly", dir: "sideways" })).toBe("E_SCHEMA")
        expect(await add({ color: "FF0000" })).toBe("E_SCHEMA")
        expect(await add({ amount: 50 })).toBe("E_SCHEMA")
        expect(await add({ target: "Nichts" })).toBe("E_ADDR_NOTFOUND")
        expect(await add({ target: { el: "T", paragraph: 3 } })).toBe("E_SCHEMA")
        expect(await add({ target: { el: "A", series: 0 } })).toBe("E_SCHEMA")
        expect(await add({ target: { el: "C", series: 2 } })).toBe("E_SCHEMA")
        expect(await add({ type: "emphasis", effect: "transparency", duration: 2 })).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "anim.add", slide: "0", on: { click: "Nichts" }, target: "A", type: "entrance",
            effect: "fade" } ])).toBe("E_ADDR_NOTFOUND")
        try {
            await applyResult(deck, [ { op: "anim.add", slide: "0", target: "A", type: "entrance", effect: "fly", dir: "sideways" } ])
        }
        catch (err) {
            expect(String((err as Error).message)).toContain("valid: top, right, bottom, left")
        }
    })

    it("warn when an element that leaves lies over text (W_ANIM_STATIC)", async () => {
        const warnings = await apply(deck, [
            { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "Deckel", frame: { x: 4.5, y: 2.2, w: 2, h: 1 } } ] },
            { op: "anim.add", slide: "0", target: "Deckel", type: "exit", effect: "fade" },
            { op: "anim.add", slide: "0", target: "Knopf", type: "exit", effect: "fade" }
        ])
        expect(codes(warnings, "W_ANIM_STATIC").map((w) => w.message)).toEqual([ expect.stringContaining("'Deckel' leaves") ])
        expect(await failure(deck, [ { op: "anim.add", slide: "0", target: "Deckel", type: "exit", effect: "fade" } ])).toBeNull()
    })

    it("estimates an existing text by its largest font size and its paragraphs' alignment (W_ANIM_STATIC)", async () => {
        /*  a small first line over a large one; a short line on the right  */
        await apply(deck, [ { op: "el.add", slide: "1", elements: [
            { type: "textbox", name: "Gross", frame: { x: 0.5, y: 1.5, w: 6, h: 4 },
                text: [ { runs: [ { text: "klein", size: 10 } ] }, { runs: [ { text: "eine sehr große Zeile", size: 40 } ] } ] },
            { type: "textbox", name: "Rechts", frame: { x: 7, y: 1.5, w: 5.5, h: 1 }, text: [ { text: "rechts", alignment: "right" } ] },
            { type: "shape", shape: "rect", name: "Unten", frame: { x: 0.6, y: 2.3, w: 1, h: 0.5 } },
            { type: "shape", shape: "rect", name: "Links", frame: { x: 7.1, y: 1.6, w: 1.5, h: 0.5 } } ] } ])
        const warnings = await apply(deck, [ { op: "anim.add", slide: "1", target: "Unten", type: "exit", effect: "fade" },
            { op: "anim.add", slide: "1", target: "Links", type: "exit", effect: "fade" } ])
        expect(codes(warnings, "W_ANIM_STATIC").map((w) => w.message)).toEqual([ expect.stringMatching(/'Unten-[^']*' leaves .* 'Gross-/) ])
    })
})

describe("text and chart data that shrink", () => {
    /*  the paragraphs the effects of a slide animate, as written  */
    const ranges = async (): Promise<string[]> =>
        [ ...timingText(await slideDoc(deck, 0)).matchAll(/<p:pRg st="(\d+)" end="(\d+)"\/>/g) ].map((m) => `${m[1]}-${m[2]}`)

    it("el.set text with fewer paragraphs takes the effects on the others along (W_ANIM_DROPPED)", async () => {
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "append", steps: [
            { target: { el: "T", paragraph: "each" }, type: "entrance", effect: "fade" },
            { target: "A", type: "entrance", effect: "fly", dir: "left" } ] } ])
        expect(await ranges()).toEqual([ "0-0", "0-0", "1-1", "1-1", "2-2", "2-2" ])
        const warnings = await apply(deck, [ { op: "el.set", slide: "0", name: "T", text: "nur eins" } ])
        expect(codes(warnings, "W_ANIM_DROPPED").map((w) => w.message))
            .toEqual([ expect.stringMatching(/'T-[^']*' has 1 paragraph\(s\) now: 2 animation effect\(s\) on the parts it no longer has go/) ])
        expect(await ranges()).toEqual([ "0-0", "0-0" ])
        expect((await animsOf(0))?.main.map(bare)).toEqual([ { el: "T", paragraph: 0 }, "A" ])
        expect(timingText(await slideDoc(deck, 0))).toMatch(/<p:bldP spid="\d+" grpId="0" build="p"/)
        expect(await verifyFile(deck)).toEqual([])
    })

    it("drops a paragraph effect planned before the text shrinks, and the build entry it leaves empty", async () => {
        const warnings = await apply(deck, [
            { op: "anim.add", slide: "0", target: { el: "T", paragraph: [ 1, 2 ] }, type: "entrance", effect: "fade" },
            { op: "el.set", slide: "0", name: "T", text: "nur eins" } ])
        expect(codes(warnings, "W_ANIM_DROPPED").map((w) => w.message)).toEqual([ expect.stringContaining("2 animation effect(s)") ])
        expect(timingText(await slideDoc(deck, 0))).toBe("")
        expect(await verifyFile(deck)).toEqual([])
        /*  so on an element the document adds  */
        expect(codes(await apply(deck, [
            { op: "el.add", slide: "0", elements: [ { type: "textbox", name: "U", frame: { x: 9, y: 1, w: 3, h: 1 }, text: "a\nb\nc" } ] },
            { op: "anim.add", slide: "0", target: { el: "U", paragraph: 2 }, type: "entrance", effect: "fade" },
            { op: "anim.add", slide: "0", target: { el: "U", paragraph: 0 }, type: "entrance", effect: "fade" },
            { op: "el.set", slide: "0", name: "U", text: "a" } ]), "W_ANIM_DROPPED").map((w) => w.message))
            .toEqual([ expect.stringContaining("'U' has 1 paragraph(s) now: 1 animation effect(s)") ])
        expect(await ranges()).toEqual([ "0-0", "0-0" ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("warns only of effects no anim op of the document removes anyway; --strict fails on it", async () => {
        await apply(deck, [ { op: "anim.add", slide: "0", target: { el: "T", paragraph: 2 }, type: "entrance", effect: "fade" } ])
        const shrink = { op: "el.set", slide: "0", name: "T", text: "eins\nzwei" }
        const before = readFileSync(deck)
        await expect(executeOps(deck, { ops: [ shrink ] } as never, { ...OPTS, strict: true })).rejects.toMatchObject({ code: "E_LINT" })
        expect(readFileSync(deck).equals(before)).toBe(true)
        /*  the effect cleared before or after the change: nothing to report  */
        expect(codes(await apply(deck, [ shrink, { op: "anim.set", slide: "0", mode: "replace", steps: [
            { target: { el: "T", paragraph: "each" }, type: "entrance", effect: "wipe", dir: "left" } ] } ]), "W_ANIM_DROPPED")).toEqual([])
        expect(await ranges()).toEqual([ "0-0", "0-0", "1-1", "1-1" ])
        expect(codes(await apply(deck, [ { op: "anim.clear", slide: "0", target: "T" }, { op: "el.set", slide: "0", name: "T", text: "x" } ]),
            "W_ANIM_DROPPED")).toEqual([])
        /*  more paragraphs: every effect stays  */
        await apply(deck, [ { op: "anim.add", slide: "0", target: { el: "T", paragraph: "each" }, type: "entrance", effect: "fade" } ])
        expect(codes(await apply(deck, [ { op: "el.set", slide: "0", name: "T", text: "a\nb" } ]), "W_ANIM_DROPPED")).toEqual([])
        expect(await ranges()).toEqual([ "0-0", "0-0" ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("names the effect that starts on click once the click effect it played with goes", async () => {
        await apply(deck, [ { op: "anim.add", slide: "0", target: { el: "T", paragraph: "each" }, type: "entrance", effect: "fade" } ])
        /*  A joins the last click (the third paragraph's), which goes: A
            starts it on click now, as when PowerPoint's pane deletes a
            click's first effect  */
        const warnings = await apply(deck, [ { op: "el.set", slide: "0", name: "T", text: "a\nb" },
            { op: "anim.add", slide: "0", target: "A", type: "entrance", effect: "fade", start: "with" } ])
        expect(codes(warnings, "W_ANIM_DROPPED").map((w) => w.message)).toEqual([ expect.stringMatching(new RegExp("'T-[^']*' has 2 "
            + "paragraph\\(s\\) now: 1 animation effect\\(s\\) on the parts it no longer has go -- animate it anew \\(anim\\.set\\) if it "
            + "should still build; 'A-[^']*' played with a click that went and starts on click now")) ])
        expect((await animsOf(0))?.main.map((st) => [ bare(st), st.start ])).toEqual([ [ { el: "T", paragraph: "each" }, "click" ], [ "A", "click" ] ])
        expect(await verifyFile(deck)).toEqual([])
        /*  an effect that played with a click that stays: no word of it  */
        expect(codes(await apply(deck, [ { op: "anim.add", slide: "0", target: "Knopf", type: "entrance", effect: "fade", start: "with" },
            { op: "el.set", slide: "0", name: "T", text: "a" } ]), "W_ANIM_DROPPED").map((w) => w.message))
            .toEqual([ expect.not.stringContaining("on click now") ])
    })

    it("slide.fill text of a placeholder with fewer paragraphs takes the effects on the others along", async () => {
        await apply(deck, [ { op: "slide.fill", slide: "0", placeholders: { body: { text: "a\nb\nc" } } } ])
        const body = (await stateOf(deck)).slides[0]?.shapes.find((sh) => sh.placeholderKind === "body")?.name as string
        await apply(deck, [ { op: "anim.add", slide: "0", target: { el: body, paragraph: "each" }, type: "entrance", effect: "fade" } ])
        const warnings = await apply(deck, [ { op: "slide.fill", slide: "0", placeholders: { body: { text: "a\nb" } } } ])
        expect(codes(warnings, "W_ANIM_DROPPED").map((w) => w.message)).toEqual([ expect.stringContaining("has 2 paragraph(s) now: 1 animation") ])
        expect(await ranges()).toEqual([ "0-0", "0-0", "1-1", "1-1" ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("el.set data without a series or category takes the effects on it along", async () => {
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "append", steps: [
            { target: { el: "C", series: 1 }, type: "entrance", effect: "fade" },
            { target: { el: "C", category: 1 }, type: "entrance", effect: "fade" },
            { target: { el: "C", series: 0 }, type: "entrance", effect: "fade" } ] } ])
        const warnings = await apply(deck, [ { op: "el.set", slide: "0", name: "C",
            data: { categories: [ "a" ], series: [ { name: "s1", values: [ 1 ] } ] } } ])
        expect(codes(warnings, "W_ANIM_DROPPED").map((w) => w.message))
            .toEqual([ expect.stringMatching(/'C-[^']*' has 1 series and 1 categories now: 2 animation effect/) ])
        expect((await animsOf(0))?.main.map(bare)).toEqual([ { el: "C", series: 0 } ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("verify flags an effect on a paragraph or series its shape lacks; an apply keeps such an input defect", async () => {
        await apply(deck, [
            { op: "anim.add", slide: "0", target: { el: "T", paragraph: 2 }, type: "entrance", effect: "fade" },
            { op: "anim.add", slide: "0", target: { el: "C", series: 1 }, type: "entrance", effect: "fade" } ])
        expect(await verifyFile(deck)).toEqual([])
        await craftSlide(deck, 0, (xml) => xml.replace(/<p:pRg st="2" end="2"\/>/g, "<p:pRg st=\"5\" end=\"5\"/>")
            .replace(/seriesIdx="1"/g, "seriesIdx=\"4\""))
        expect(await verifyFile(deck)).toEqual([
            expect.stringMatching(/slide\d+\.xml: an animation effect of shape id \d+ targets paragraph 5, the shape has 3$/),
            expect.stringMatching(/an animation effect of shape id \d+ targets series 4 \/ category -4, the chart has 2 series and 2 categories$/) ])
        /*  an apply editing the slide, or copying it, keeps the defect
            and reports it; one shrinking the text removes the effect  */
        const warnings = async (ops: unknown[]): Promise<unknown[]> => (await executeOps(deck, { ops } as never, OPTS)).warnings as unknown[]
        expect(codes(await warnings([ { op: "el.set", slide: "0", name: "A", text: "B" }, { op: "slide.copy", slide: "0" } ]),
            "W_INPUT_DEFECT").map((w) => w.message)).toEqual([ expect.stringContaining("targets paragraph 5") ])
        expect(codes(await warnings([ { op: "el.set", slide: "0", name: "T", text: "eins" },
            { op: "el.set", slide: "0", name: "C", data: { categories: [ "a", "b" ], series: [ { name: "s1", values: [ 1, 2 ] } ] } } ]),
        "W_ANIM_DROPPED")).toHaveLength(2)
        expect((await verifyFile(deck)).filter((f) => f.includes("slide1.xml"))).toEqual([])
    })
})

describe("the timing guard and verify", () => {
    const effect = (id: number, spid: string, grp: number): string => `<p:par><p:cTn id="${id}" presetID="10" presetClass="entr" `
        + `presetSubtype="0" fill="hold" grpId="${grp}" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>`
        + `<p:set><p:cBhvr><p:cTn id="${id + 1}" dur="1"/><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:par>`
    const slide = (effects: string, ids = [ "2", "3" ]): string =>
        `<p:sld xmlns:a="a" xmlns:p="p"><p:cSld><p:spTree>${ids.map((id) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="s${id}"/></p:nvSpPr></p:sp>`).join("")}`
        + "</p:spTree></p:cSld><p:timing><p:tnLst><p:par><p:cTn id=\"1\" nodeType=\"tmRoot\"><p:childTnLst><p:seq><p:cTn id=\"2\" nodeType=\"mainSeq\">"
        + `<p:childTnLst><p:par><p:cTn id="3"><p:childTnLst><p:par><p:cTn id="4"><p:childTnLst>${effects}</p:childTnLst></p:cTn></p:par>`
        + "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing></p:sld>"

    it("lets effects appear only with an animation op and go only with their shape or a clear", () => {
        const before = slide(effect(5, "2", 0) + effect(7, "3", 0))
        expect(changedTiming(before, before, undefined)).toEqual([])
        /*  an effect appears: only with an op that adds  */
        const more = slide(effect(5, "2", 0) + effect(7, "3", 0) + effect(9, "2", 1))
        expect(changedTiming(before, more, undefined)).toHaveLength(1)
        expect(changedTiming(before, more, { adds: true, clears: [] })).toEqual([])
        /*  an effect changes or goes: only with its shape or a clear  */
        const changed = slide(effect(5, "2", 0) + effect(7, "3", 1))
        expect(changedTiming(before, changed, { adds: true, clears: [] }).length).toBeGreaterThan(0)
        const gone = slide(effect(5, "2", 0))
        expect(changedTiming(before, gone, { adds: true, clears: [] })).toHaveLength(1)
        expect(changedTiming(before, gone, { adds: false, clears: [ { seq: null, target: 3 } ] })).toEqual([])
        expect(changedTiming(before, slide(effect(5, "2", 0), [ "2" ]), undefined)).toEqual([])
        /*  the order of the effects that stay  */
        expect(changedTiming(before, slide(effect(7, "3", 0) + effect(5, "2", 0)), { adds: true, clears: [] })).toHaveLength(1)
    })

    it("lets exactly the effects on parts beyond a shrunk text or chart go", () => {
        const para = (id: number, spid: string, p: number): string => effect(id, spid, 0)
            .replace(`<p:spTgt spid="${spid}"/>`, `<p:spTgt spid="${spid}"><p:txEl><p:pRg st="${p}" end="${p}"/></p:txEl></p:spTgt>`)
        const before = slide(para(5, "2", 0) + para(7, "2", 1) + para(9, "2", 2) + effect(11, "3", 0))
        const beyond = { adds: false, clears: [ { seq: null, target: 2, beyond: { paragraphs: 1 } } ] }
        expect(changedTiming(before, slide(para(5, "2", 0) + effect(11, "3", 0)), beyond)).toEqual([])
        /*  one in range, another shape's, a shape's whole: they stay  */
        expect(changedTiming(before, slide(effect(11, "3", 0)), beyond)).toHaveLength(1)
        expect(changedTiming(before, slide(para(5, "2", 0)), beyond)).toHaveLength(1)
        expect(changedTiming(before, slide(para(5, "2", 0) + para(7, "2", 1) + effect(11, "3", 0)),
            { adds: false, clears: [ { seq: null, target: 3, beyond: { paragraphs: 0 } } ] })).toHaveLength(1)
        expect(changedTiming(before, slide(para(5, "2", 0) + effect(11, "3", 0)), { adds: false, clears: [] })).toHaveLength(1)
    })

    it("the content guard blocks a touched slide's animations or transition changed although no op asked", async () => {
        await apply(deck, [
            { op: "anim.add", slide: "0", target: "A", type: "entrance", effect: "fade" },
            { op: "anim.add", slide: "0", target: { el: "T", paragraph: 1 }, type: "entrance", effect: "wipe", dir: "left" },
            { op: "slide.fill", slide: "0", transition: { type: "fade" } } ])
        const part = (await stateOf(deck)).slides[0]?.part as string
        const before = await JSZip.loadAsync(readFileSync(deck))
        await apply(deck, [ { op: "el.set", slide: "0", name: "A", text: "B" } ])
        const bytes = readFileSync(deck)
        const out = await (await JSZip.loadAsync(bytes)).file(part)?.async("string") as string

        /*  the output with its slide sabotaged  */
        const sabotaged = async (edit: (xml: string) => string): Promise<JSZip> => {
            const zip = await JSZip.loadAsync(bytes)
            zip.file(part, edit(out))
            return await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" }))
        }
        const exp = (more: object = {}): Parameters<typeof verifyContent>[2] =>
            [ { source: part, label: "#0", notes: false, assets: "same", ...more }, { source: null, label: "#1", notes: false, assets: "same" } ]
        const blocked = async (zip: JSZip, more?: object): Promise<string> => (await verifyContent(before, zip, exp(more))).blocked.join(" ")
        expect(await blocked(await JSZip.loadAsync(bytes))).toBe("")

        /*  an effect gone: blocked, unless an op clears it or a repair
            of the slide's references may have changed the animations  */
        const effects = [ ...out.matchAll(/<p:par><p:cTn id="\d+" presetID[\s\S]*?<\/p:cTn><\/p:par>/g) ].map((m) => m[0])
        expect(effects).toHaveLength(2)
        const gone = await sabotaged((xml) => xml.replace(effects[1] as string, ""))
        expect(await blocked(gone)).toMatch(/an animation effect of the main sequence would change or go although no op removed it/)
        expect(await blocked(gone, { timing: { adds: false, clears: [ { seq: "main", target: null } ] } })).toBe("")
        expect(await blocked(gone, { timingRepaired: true })).toBe("")
        /*  an effect more: blocked, unless an op adds effects  */
        const more = await sabotaged((xml) => xml.replace(effects[1] as string, `${effects[1] as string}${(effects[0] as string)
            .replace(/id="(\d+)"/g, (_, id: string) => `id="${Number(id) + 100}"`)}`))
        expect(await blocked(more)).toMatch(/an animation effect would appear or change although no op animates the slide/)
        expect(await blocked(more, { timing: { adds: true, clears: [] } })).toBe("")
        expect(await blocked(more, { timingRepaired: true })).toBe("")
        /*  the transition changed: blocked, unless an op sets it  */
        expect(out).toContain("<p:fade/>")
        const cut = await sabotaged((xml) => xml.replaceAll("<p:fade/>", "<p:cut/>"))
        expect(await blocked(cut)).toMatch(/the slide transition would change although no op set it/)
        expect(await blocked(cut, { transition: true })).toBe("")
        expect(await blocked(await sabotaged((xml) => xml.replace(/<p:transition[\s\S]*?<\/p:transition>/, ""))))
            .toMatch(/the slide transition would change/)
    })

    it("verify flags duplicate time node ids and a build entry without its effect", async () => {
        await apply(deck, [ { op: "anim.add", slide: "0", target: "A", type: "entrance", effect: "fade" } ])
        await craftSlide(deck, 0, (xml) => xml.replace("<p:cTn id=\"5\"", "<p:cTn id=\"4\"")
            .replace("</p:bldLst>", "<p:bldP spid=\"2\" grpId=\"7\"/></p:bldLst>"))
        const findings = (await verifyFile(deck)).join(" ")
        expect(findings).toContain("animation time node id 4 is used twice")
        expect(findings).toContain("(group 7) has no effect")
    })

    it("verify takes a build entry whose effect has no build group, as PowerPoint saves a group child's", async () => {
        await apply(deck, [ { op: "anim.add", slide: "0", target: "A", type: "emphasis", effect: "growShrink" } ])
        await craftSlide(deck, 0, (xml) => xml.replace(/(presetClass="emph"[^>]*?) grpId="0"/, "$1"))
        expect((await slideDoc(deck, 0)).documentElement?.toString()).toMatch(/<p:bldP spid="\d+" grpId="0"/)
        expect(await verifyFile(deck)).toEqual([])
    })
})
