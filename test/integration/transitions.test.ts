/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: slide transitions and Morph. The `transition` field of
**  slide.add and slide.fill sets a slide's transition and `state` reads
**  it back in the same form; "none" removes it; a transition another
**  program wrote stays byte for byte unless an op addresses it, its sound
**  stays even then. slide.morph copies a slide (its animations dropped),
**  applies the changes and gives the copy the Morph transition; the apply
**  reports the pairing (also on --dry-run) and W_MORPH_UNMATCHED flags an
**  element meant to morph without a partner. Unknown transitions fail at
**  plan time; the guard and the verify rules catch what the plan did not
**  ask for.
*/

import { beforeEach, describe, expect, it } from "vitest"
import { readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import JSZip from "jszip"
import { changedTransition } from "../../src/engine/guard.js"
import { verifyFile } from "../../src/engine/verify.js"
import { executeOps } from "../../src/commands/apply.js"
import type { MorphReport } from "../../src/core/ops/morph.js"
import { OPTS, apply, applyResult, craftSlide, failure, freshDeck, stateOf } from "../util/elements.js"

let deck: string

/**  the transition of every slide as state reads it  */
const transitions = async (): Promise<unknown[]> => (await stateOf(deck)).slides.map((s) => s.transition ?? null)

/**  the raw bytes of every slide part  */
const slideBytes = async (): Promise<Map<string, string>> => {
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const out = new Map<string, string>()
    for (const name of Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f)))
        out.set(name, await (zip.file(name) as JSZip.JSZipObject).async("string"))
    return out
}

/**  the warnings of one code  */
const codes = (warnings: unknown[], code: string): { code: string, element?: string, message: string }[] =>
    (warnings as { code: string, element?: string, message: string }[]).filter((w) => w.code === code)

/**  a transition PowerPoint wrote: Vortex with a sound, after 4 s  */
const FOREIGN = "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice "
    + "xmlns:p14=\"http://schemas.microsoft.com/office/powerpoint/2010/main\" Requires=\"p14\"><p:transition spd=\"slow\" p14:dur=\"3000\" "
    + "advTm=\"4000\"><p14:vortex dir=\"r\"/></p:transition></mc:Choice><mc:Fallback><p:transition spd=\"slow\" advTm=\"4000\"><p:fade/>"
    + "</p:transition></mc:Fallback></mc:AlternateContent>"

/**  three slides: "Eins" with boxes A, B and a text T, "Zwei", "Drei"  */
beforeEach(async () => {
    deck = await freshDeck(`transitions-${Math.random().toString(36).slice(2)}.pptx`)
    await apply(deck, [
        { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "Eins" } }, ref: "e" },
        { op: "el.add", slide: "$e", elements: [
            { type: "shape", shape: "rect", name: "A", frame: { x: 1, y: 2, w: 2, h: 1 }, text: "A", fill: "accent1" },
            { type: "shape", shape: "ellipse", name: "B", frame: { x: 4, y: 2, w: 1, h: 1 }, fill: "accent2" },
            { type: "textbox", name: "T", frame: { x: 1, y: 4, w: 6, h: 1 }, text: "drei kleine Worte" }
        ] },
        { op: "anim.add", slide: "$e", target: "A", type: "entrance", effect: "fade" },
        { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "Zwei" } } },
        { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "Drei" } } }
    ])
})

describe("transition field", () => {
    it("sets, reads back, replaces and removes a transition", async () => {
        await apply(deck, [
            { op: "slide.fill", slide: "title:Eins", transition: { type: "fade" } },
            { op: "slide.fill", slide: "title:Zwei", transition: { type: "push", dir: "left", duration: 0.8, advance: { after: 3 } } },
            { op: "slide.add", layout: "CONTENT", transition: { type: "morph", by: "word" } },
            { op: "slide.add", layout: "CONTENT", transition: { type: "wipe", advance: { click: false, after: 2 } } }
        ])
        expect(await transitions()).toEqual([ { type: "fade", dir: "smoothly" },
            { type: "push", dir: "left", duration: 0.8, advance: { after: 3 } }, null, { type: "morph", by: "word" },
            { type: "wipe", dir: "left", advance: { click: false, after: 2 } } ])
        await apply(deck, [
            { op: "slide.fill", slide: "title:Eins", transition: "none" },
            { op: "slide.fill", slide: "title:Zwei", transition: { type: "none", advance: { after: 5 } } }
        ])
        expect((await transitions()).slice(0, 2)).toEqual([ null, { type: "none", advance: { after: 5 } } ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("shows the type at the summary level", async () => {
        await apply(deck, [ { op: "slide.fill", slide: "title:Zwei", transition: { type: "cube", dir: "top" } } ])
        const out = await import("../../src/commands/state.js").then((m) => m.cmdState([ deck, "--level", "summary" ]))
        const slides = (out.result as { slides: Record<string, unknown>[] }).slides
        expect(slides.map((s) => s.transition ?? null)).toEqual([ null, "cube", null ])
        const text = await import("../../src/commands/state.js").then((m) => m.cmdState([ deck, "--level", "text" ]))
        expect((text.result as { slides: Record<string, unknown>[] }).slides[1]?.transition).toEqual({ type: "cube", dir: "top" })
    })

    it("fails at plan time naming the valid values", async () => {
        const err = async (transition: unknown): Promise<string> => {
            try {
                await executeOps(deck, { ops: [ { op: "slide.fill", slide: "0", transition } ] } as never, OPTS)
                return ""
            }
            catch (e) {
                return String((e as Error).message)
            }
        }
        expect(await err({ type: "swoosh" })).toMatch(/unknown transition 'swoosh' -- valid: .*push/)
        expect(await err({ type: "push", dir: "up" })).toMatch(/has no dir 'up' -- valid: top, right, left, bottom/)
        expect(await err({ type: "fade", by: "word" })).toMatch(/takes no 'by'/)
        expect(await failure(deck, [ { op: "slide.fill", slide: "0", transition: { type: "fade", advance: { soon: true } } } ]))
            .toBe("E_SCHEMA")
    })

    it("keeps a foreign transition byte for byte unless an op sets it", async () => {
        await craftSlide(deck, 1, (xml) => xml.replace("</p:clrMapOvr>", `</p:clrMapOvr>${FOREIGN}`))
        expect((await transitions())[1]).toEqual({ type: "vortex", dir: "left", advance: { after: 4 } })
        const part = (await stateOf(deck)).slides[1]?.part as string
        const before = (await slideBytes()).get(part) as string
        /*  another op on the slide, a copy of it, an op on another slide  */
        await apply(deck, [ { op: "el.add", slide: "title:Zwei", elements: [ { type: "textbox", name: "N", frame: { x: 1, y: 5, w: 2, h: 1 },
            text: "neu" } ] }, { op: "slide.copy", slide: "title:Zwei" }, { op: "slide.fill", slide: "title:Drei", transition: { type: "fade" } } ])
        const after = await slideBytes()
        expect((after.get(part) as string)).toContain(FOREIGN)
        expect(before).toContain(FOREIGN)
        expect((await transitions()).slice(1, 3)).toEqual([ { type: "vortex", dir: "left", advance: { after: 4 } },
            { type: "vortex", dir: "left", advance: { after: 4 } } ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("keeps the sound of a transition it replaces", async () => {
        const part = (await stateOf(deck)).slides[2]?.part as string
        const zip = await JSZip.loadAsync(readFileSync(deck))
        const rels = `ppt/slides/_rels/${path.posix.basename(part)}.rels`
        zip.file("ppt/media/chime.wav", Buffer.from("RIFF0000WAVEfmt "))
        zip.file("[Content_Types].xml", (await zip.file("[Content_Types].xml")?.async("string") ?? "")
            .replace("<Default ", "<Default Extension=\"wav\" ContentType=\"audio/wav\"/><Default "))
        zip.file(rels, (await zip.file(rels)?.async("string") ?? "").replace("</Relationships>",
            "<Relationship Id=\"rIdSnd\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio\" "
            + "Target=\"../media/chime.wav\"/></Relationships>"))
        const sound = "<p:sndAc><p:stSnd><p:snd r:embed=\"rIdSnd\" name=\"chime.wav\"/></p:stSnd></p:sndAc>"
        zip.file(part, (await zip.file(part)?.async("string") ?? "").replace("</p:clrMapOvr>",
            `</p:clrMapOvr><p:transition spd="slow"><p:fade/>${sound}</p:transition>`))
        writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
        expect(await verifyFile(deck)).toEqual([])
        await apply(deck, [ { op: "slide.fill", slide: "title:Drei", transition: { type: "push", duration: 2 } } ])
        const xml = (await slideBytes()).get(part) as string
        expect(xml.match(/<p:snd r:embed="rIdSnd"/g)?.length).toBe(2)
        expect((await transitions())[2]).toEqual({ type: "push", dir: "bottom", duration: 2, sound: true })
        await apply(deck, [ { op: "slide.fill", slide: "title:Drei", transition: "none" } ])
        expect((await transitions())[2]).toEqual({ type: "none", sound: true })
        expect((await JSZip.loadAsync(readFileSync(deck))).file("ppt/media/chime.wav")).not.toBeNull()
    })
})

describe("transition repairs and input defects", () => {
    /**  give slide `index` a transition with a sound whose file is missing  */
    const deadSound = async (index: number): Promise<string> => {
        const part = (await stateOf(deck)).slides[index]?.part as string
        const zip = await JSZip.loadAsync(readFileSync(deck))
        const rels = `ppt/slides/_rels/${path.posix.basename(part)}.rels`
        zip.file(rels, (await zip.file(rels)?.async("string") ?? "").replace("</Relationships>",
            "<Relationship Id=\"rIdSnd\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio\" "
            + "Target=\"../media/gone.wav\"/></Relationships>"))
        zip.file(part, (await zip.file(part)?.async("string") ?? "").replace("</p:clrMapOvr>", "</p:clrMapOvr><p:transition spd=\"slow\">"
            + "<p:fade/><p:sndAc><p:stSnd><p:snd r:embed=\"rIdSnd\" name=\"g.wav\"/></p:stSnd></p:sndAc></p:transition>"))
        writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
        return part
    }

    it("repairs a transition sound whose file is missing", async () => {
        await deadSound(1)
        const warnings = await apply(deck, [ { op: "meta.props", set: { title: "x" } } ])
        expect(codes(warnings, "W_REPAIRED").length).toBe(1)
        expect((await transitions())[1]).toEqual({ type: "fade", dir: "smoothly", duration: 1 })
    })

    it("leaves a dead sound out of the Morph copy, keeping its fallback", async () => {
        await deadSound(1)
        await apply(deck, [ { op: "slide.morph", from: "title:Zwei", ref: "m" } ])
        const part = (await stateOf(deck)).slides[2]?.part as string
        const xml = (await slideBytes()).get(part) as string
        expect(xml).toContain("<mc:Fallback><p:transition spd=\"slow\"><p:fade/></p:transition></mc:Fallback>")
        expect(xml).not.toContain("p:sndAc")
    })

    it("copies a slide whose transition lies out of order, and puts a new one in order", async () => {
        await craftSlide(deck, 2, (xml) => xml.replace("</p:sld>", "<p:transition><p:fade/></p:transition></p:sld>"))
        await craftSlide(deck, 0, (xml) => xml.replace(/(<p:timing>[\s\S]*<\/p:timing>)/, "$1<p:transition><p:fade/></p:transition>"))
        const warnings = await executeOps(deck, { ops: [ { op: "slide.copy", slide: "title:Drei" }, { op: "slide.copy", slide: "title:Eins" } ] } as never,
            OPTS).then((r) => r.warnings)
        expect(codes(warnings, "W_INPUT_DEFECT").length).toBe(1)
        await executeOps(deck, { ops: [ { op: "slide.fill", slide: "0", transition: { type: "push" } } ] } as never, OPTS)
        const xml = (await slideBytes()).get((await stateOf(deck)).slides[0]?.part as string) as string
        expect(xml).toMatch(/<\/p:clrMapOvr><p:transition spd="slow"><p:push dir="u"\/><\/p:transition><p:timing>/)
    })

    it("reads a cut back without a duration", async () => {
        await apply(deck, [ { op: "slide.fill", slide: "0", transition: { type: "cut" } },
            { op: "slide.fill", slide: "1", transition: { type: "cut", dir: "throughBlack", duration: 2 } } ])
        expect((await transitions()).slice(0, 2)).toEqual([ { type: "cut" }, { type: "cut", dir: "throughBlack", duration: 2 } ])
    })
})

describe("transition guard and verify", () => {
    it("finds a changed transition", () => {
        const slide = (t: string): string => `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld/>${t}</p:sld>`
        expect(changedTransition(slide(FOREIGN), slide(FOREIGN))).toBe(false)
        expect(changedTransition(slide(FOREIGN), slide(""))).toBe(true)
        expect(changedTransition(slide(""), slide("<p:transition><p:fade/></p:transition>"))).toBe(true)
        expect(changedTransition(slide(FOREIGN), slide(FOREIGN.replace("4000", "5000")))).toBe(true)
    })

    it("flags a malformed transition", async () => {
        await craftSlide(deck, 1, (xml) => xml.replace("</p:clrMapOvr>", "</p:clrMapOvr><mc:AlternateContent "
            + "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"p159\"><p:transition>"
            + "<p:fade/></p:transition></mc:Choice><mc:Fallback/></mc:AlternateContent>"))
        await craftSlide(deck, 2, (xml) => xml.replace("</p:clrMapOvr>", "</p:clrMapOvr><p:timing><p:tnLst/></p:timing>")
            .replace("</p:sld>", "<p:transition><p:fade/></p:transition></p:sld>"))
        const findings = (await verifyFile(deck)).join("\n")
        expect(findings).toMatch(/requires the undeclared prefix 'p159'/)
        expect(findings).toMatch(/mc:Fallback of the slide transition holds 0 transitions/)
        expect(findings).toMatch(/out of the schema order/)
    })

    it("flags a slide with two transitions", async () => {
        await craftSlide(deck, 1, (xml) => xml.replace("</p:clrMapOvr>", "</p:clrMapOvr><p:transition><p:fade/></p:transition>"
            + "<p:transition><p:cut/></p:transition>"))
        expect(await verifyFile(deck)).toEqual([ expect.stringMatching(/slide\d+\.xml: 2 slide transitions$/) ])
    })

    it("flags an undeclared ignorable prefix", async () => {
        await craftSlide(deck, 1, (xml) => xml.replace("<p:sld ", "<p:sld xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
            + "mc:Ignorable=\"p14 v\" "))
        expect((await verifyFile(deck)).join("\n")).toMatch(/mc:Ignorable names the undeclared prefix 'p14'/)
    })
})

describe("slide.morph", () => {
    it("copies, changes, drops the animations and sets Morph", async () => {
        const result = await applyResult(deck, [
            { op: "slide.morph", from: "title:Eins", ref: "m", by: "word", changes: [
                { op: "el.set", name: "A", frame: { x: 8, y: 4 }, fill: "accent3" },
                { op: "el.set", name: "T", text: "drei große Worte" },
                { op: "el.rm", name: "B" },
                { op: "el.add", elements: [ { type: "shape", shape: "diamond", name: "C", frame: { x: 4, y: 5, w: 1, h: 1 } } ] }
            ] },
            { op: "el.set", slide: "$m", name: "A", text: "A neu" }
        ])
        const state = await stateOf(deck)
        expect(state.slides.map((s) => s.title)).toEqual([ "Eins", "Eins", "Zwei", "Drei" ])
        const copy = state.slides[1]
        expect(copy?.transition).toEqual({ type: "morph", by: "word", duration: 1 })
        expect(copy?.animations).toBeUndefined()
        expect(state.slides[0]?.animations?.main.length).toBe(1)
        const names = (i: number): string[] => (state.slides[i]?.shapes ?? []).map((s) => s.name)
        /*  the copy keeps the names of the elements planned on its source  */
        expect(names(1).filter((n) => n.startsWith("A-"))).toEqual(names(0).filter((n) => n.startsWith("A-")))
        expect(state.slides[1]?.shapes.find((s) => s.name.startsWith("A-"))?.frame).toMatchObject({ x: 8, y: 4 })
        expect(result.result.slides.m).toEqual({ id: copy?.id, index: 1 })
        const report = (result.result as { morph?: MorphReport[] }).morph
        expect(report).toHaveLength(1)
        /*  A and T change their text: a shape with another text pairs
            only as a "!!" pair  */
        expect(report?.[0]).toMatchObject({ index: 1, id: copy?.id, by: "word", fadeOut: [ "A", "B", "T" ], fadeIn: [ "A", "T", "C" ] })
        expect(codes(result.warnings, "W_MORPH_UNMATCHED").map((w) => w.message)).toEqual([
            expect.stringMatching(/^'A' changes its text: .* \(its matching words still move\); rename both to '!!A'/),
            expect.stringMatching(/^'T' changes its text: /) ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("reports the pairing on --dry-run and flags elements meant to morph", async () => {
        const ops = [
            { op: "el.add", slide: "title:Zwei", elements: [ { type: "shape", shape: "rect", name: "A", frame: { x: 5, y: 2, w: 2, h: 1 },
                text: "anders" }, { type: "textbox", name: "!!Wort", frame: { x: 1, y: 5, w: 2, h: 1 }, text: "x" } ] },
            { op: "slide.fill", slide: "title:Zwei", transition: { type: "morph" } }
        ]
        const dry = await executeOps(deck, { ops } as never, { ...OPTS, dryRun: true })
        const report = dry.result.morph?.[0]
        expect(report).toMatchObject({ index: 1, id: expect.any(Number), by: "object" })
        expect(report?.fadeIn).toEqual(expect.arrayContaining([ "A", "!!Wort" ]))
        expect(report?.fadeOut).toEqual(expect.arrayContaining([ "A", "B", "T" ]))
        const unmatched = codes(dry.warnings, "W_MORPH_UNMATCHED")
        expect(unmatched.map((w) => w.element).sort()).toEqual([ "!!Wort", "A" ])
        expect(unmatched.find((w) => w.element === "A")?.message).toMatch(/rename both to '!!A'/)
        await expect(executeOps(deck, { ops } as never, { ...OPTS, strict: true, dryRun: true })).rejects.toMatchObject({ code: "E_LINT" })
    })

    it("pairs '!!' names, never with others, and by content", async () => {
        const result = await applyResult(deck, [
            { op: "el.set", slide: "title:Eins", name: "A", rename: "!!Kachel" },
            { op: "slide.morph", from: "title:Eins", changes: [
                { op: "el.set", name: "!!Kachel", rename: "Kachel" },
                { op: "el.set", name: "B", rename: "!!Kreis" }
            ] },
            { op: "el.set", slide: "index:1", name: "Kachel", rename: "!!Kachel" },
            { op: "el.add", slide: "title:Zwei", elements: [ { type: "textbox", name: "Wieder", frame: { x: 1, y: 4, w: 6, h: 1 },
                text: "drei kleine Worte" } ] },
            { op: "slide.fill", slide: "title:Zwei", transition: { type: "morph", by: "char" } }
        ])
        const [ first, second ] = (result.result as { morph?: MorphReport[] }).morph ?? []
        expect(first?.pairs).toEqual(expect.arrayContaining([ { from: "!!Kachel", to: "!!Kachel", match: "!!" } ]))
        expect(first?.fadeOut).toContain("B")
        expect(first?.fadeIn).toContain("!!Kreis")
        /*  "!!Kreis" fades in on the copy, and it and "!!Kachel" fade out
            into "Zwei", which has no partner of their names  */
        expect(codes(result.warnings, "W_MORPH_UNMATCHED").map((w) => w.element)).toEqual([ "!!Kreis", "!!Kachel", "!!Kreis" ])
        expect(second?.pairs).toEqual(expect.arrayContaining([ { from: "T", to: "Wieder", match: "content" } ]))
    })

    it("writes an el.add name with '!!' as given, so the pair morphs", async () => {
        const ring = { type: "shape", shape: "donut", name: "!!Ring", frame: { x: 9, y: 1, w: 1, h: 1 } }
        const result = await applyResult(deck, [
            { op: "el.add", slide: "title:Eins", elements: [ ring ] },
            { op: "el.add", slide: "title:Zwei", elements: [ { ...ring, frame: { x: 1, y: 5, w: 2, h: 2 } } ] },
            { op: "slide.fill", slide: "title:Zwei", transition: { type: "morph" } },
            { op: "el.set", slide: "title:Zwei", name: "!!Ring", fill: "accent4" }
        ])
        expect(result.result.morph?.[0]?.pairs).toEqual(expect.arrayContaining([ { from: "!!Ring", to: "!!Ring", match: "!!" } ]))
        const state = await stateOf(deck)
        expect(state.slides.slice(0, 2).map((s) => s.shapes.filter((sh) => sh.name.startsWith("!!")).map((sh) => sh.name)))
            .toEqual([ [ "!!Ring" ], [ "!!Ring" ] ])
        expect(codes(result.warnings, "W_MORPH_UNMATCHED")).toEqual([])
    })

    it("rejects a second element of one '!!' name", async () => {
        const ring = { type: "shape", shape: "donut", name: "!!Ring", frame: { x: 9, y: 1, w: 1, h: 1 } }
        await apply(deck, [ { op: "el.add", slide: "title:Eins", elements: [ ring ] } ])
        expect(await failure(deck, [ { op: "el.add", slide: "title:Eins", elements: [ ring ] } ])).toBe("E_ADDR_AMBIGUOUS")
        expect(await failure(deck, [ { op: "el.add", slide: "title:Zwei", elements: [ ring, ring ] } ])).toBe("E_ADDR_AMBIGUOUS")
    })

    it("pairs with the last slide shown, leaving empty and footer placeholders out", async () => {
        const result = await applyResult(deck, [
            { op: "slide.fill", slide: "title:Zwei", hidden: true },
            { op: "el.add", slide: "title:Drei", elements: [ { type: "shape", shape: "rect", name: "A", frame: { x: 1, y: 2, w: 2, h: 1 },
                text: "A" } ] },
            { op: "slide.fill", slide: "title:Drei", transition: { type: "morph" }, slideNumber: true },
            { op: "slide.add", layout: "CONTENT", transition: { type: "morph" } }
        ])
        const [ drei, neu ] = result.result.morph ?? []
        expect(drei?.pairs).toEqual(expect.arrayContaining([ { from: "A", to: "A", match: "content" } ]))
        expect(drei?.fadeOut).toEqual(expect.arrayContaining([ "B", "T" ]))
        expect(neu?.fadeIn).toEqual([])
        /*  the new slide's empty placeholders and Drei's slide number
            are no Morph elements; Drei's title and A leave; Drei's title
            ("Drei" after "Eins") fades in, without a warning  */
        expect(neu?.fadeOut).toEqual([ "PptcPh-0", "A" ])
        expect(drei?.fadeIn).toEqual([ "PptcPh-0" ])
    })

    it("keeps the copy of a hidden slide hidden and warns that its Morph never plays (W_MORPH_HIDDEN)", async () => {
        const result = await applyResult(deck, [ { op: "slide.fill", slide: "title:Eins", hidden: true },
            { op: "slide.morph", from: "title:Eins", ref: "m", changes: [ { op: "el.set", name: "A", frame: { x: 8 } } ] } ])
        expect((await stateOf(deck)).slides.map((s) => s.hidden ?? false)).toEqual([ true, true, false, false ])
        expect(codes(result.warnings, "W_MORPH_HIDDEN").map((w) => w.message))
            .toEqual([ expect.stringMatching(/is hidden: the slide show skips it, its Morph never plays/) ])
        /*  shown again, it plays: no warning  */
        const shown = await applyResult(deck, [ { op: "slide.fill", slide: "index:1", hidden: false } ])
        expect(codes(shown.warnings, "W_MORPH_HIDDEN")).toEqual([])
        await expect(executeOps(deck, { ops: [ { op: "slide.add", layout: "CONTENT", hidden: true, transition: { type: "morph" } } ] } as never,
            { ...OPTS, strict: true })).rejects.toMatchObject({ code: "E_LINT" })
    })

    it("fails at plan time with the change's position", async () => {
        try {
            await executeOps(deck, { ops: [ { op: "slide.morph", from: "title:Eins", changes: [ { op: "el.set", name: "A", fill: "accent1" },
                { op: "el.set", name: "Nix", fill: "accent1" } ] } ] } as never, OPTS)
            expect.unreachable()
        }
        catch (e) {
            expect((e as Error).message).toMatch(/^op 0 \(slide.morph\): change 1 \(el.set\): slide has no element named 'Nix'/)
        }
        expect(await failure(deck, [ { op: "slide.morph", from: "title:Eins", changes: [ { op: "el.set", name: "A" } ] } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "slide.morph", from: "title:Eins", by: "letter" } ])).toBe("E_SCHEMA")
    })
})
