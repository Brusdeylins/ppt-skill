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
**  fail at plan time; W_ANIM_STATIC flags an exit effect over text; the
**  timing guard and the verify rules catch what the plan did not ask for.
*/

import { beforeEach, describe, expect, it } from "vitest"
import { readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import JSZip from "jszip"
import type { Document, Element } from "@xmldom/xmldom"
import { changedTiming } from "../../src/engine/guard.js"
import { verifyFile } from "../../src/engine/verify.js"
import { readTiming } from "../../src/engine/timing.js"
import { elements, serializeElement } from "../../src/engine/xml.js"
import type { AnimStepInfo, SlideAnimations } from "../../src/core/model.js"
import { apply, applyResult, craftSlide, failure, freshDeck, slideDoc, stateOf } from "../util/elements.js"

let deck: string

/**  the animations of a slide as state reads them  */
const animsOf = async (index: number): Promise<SlideAnimations | undefined> => (await stateOf(deck)).slides[index]?.animations

/**  a step's target name without the generated suffix  */
const bare = (step: AnimStepInfo): unknown => JSON.parse(JSON.stringify(step.target).replace(/-[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}/g, ""))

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
