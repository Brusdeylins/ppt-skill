/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: the character and paragraph formats of release 1.3 --
**  character spacing and capitals on runs (a paragraph's on its runs that
**  set none), indents, first-line and hanging indents and tab stops on
**  paragraphs, text columns on a box -- written by el.add (PptxGenJS's
**  output finished), el.set (kept format merged) and slide.fill, and read
**  back by `state` in the form the ops take; invalid values fail at plan
**  time with the valid ones named.
*/

import { describe, expect, it } from "vitest"
import type { Element } from "@xmldom/xmldom"
import type { ShapeInfo } from "../../src/core/model.js"
import { elements, firstElement } from "../../src/engine/xml.js"
import { OpsDocumentSchema } from "../../src/schema/ops.js"
import { DeckArchive, readTemplateInfo } from "../../src/engine/reader.js"
import { apply, failure, freshDeck, shapeNamed, slideDoc, stateOf } from "../util/elements.js"

/**  a shape of the first slide by its base name  */
const shapeInfo = async (deck: string, base: string): Promise<ShapeInfo> => {
    const shape = (await stateOf(deck)).slides[0]?.shapes.find((s) => s.name === base || s.name.startsWith(`${base}-`))
    if (shape === undefined)
        throw new Error(`no shape '${base}'`)
    return shape
}

/**  the run facts of a shape: text, spc, cap  */
const runFacts = (shape: Element): string[] =>
    elements(shape, "a:r").map((r) => {
        const rPr = firstElement(r, "a:rPr") as Element
        return `${firstElement(r, "a:t")?.textContent ?? ""}:${rPr.getAttribute("spc") ?? "-"}:${rPr.getAttribute("cap") ?? "-"}`
    })

/**  the paragraph facts of a shape: marL, indent, tab stops  */
const paraFacts = (shape: Element): string[] =>
    elements(shape, "a:p").map((p) => {
        const pPr = firstElement(p, "a:pPr")
        const tabs = pPr === null ? [] : elements(pPr, "a:tab").map((t) => `${t.getAttribute("pos")}/${t.getAttribute("algn")}`)
        return `${pPr?.getAttribute("marL") ?? "-"}:${pPr?.getAttribute("indent") ?? "-"}:${tabs.join(",")}`
    })

const TEXT = [
    { runs: [ { text: "Weit", charSpacing: 3 }, { text: " eng", charSpacing: -1.5 } ], caps: "small" },
    { text: "Name\tWert", tabs: [ { pos: 2 }, { pos: 4.5, align: "decimal" } ], indent: 0.5, firstLine: -0.25 },
    { text: "Erste Zeile eingerückt", firstLine: 0.3, caps: "all" }
]

describe("character and paragraph formats", () => {
    it("el.add writes them and state reads them back in the form the ops take", async () => {
        const deck = await freshDeck("text-gap-add.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "el.add", slide: "0", elements: [
            { type: "textbox", name: "Box", frame: { x: 1, y: 1, w: 8, h: 3 }, text: TEXT, columns: 2, columnGap: 0.4 },
            { type: "shape", name: "Form", shape: "rect", frame: { x: 1, y: 4.5, w: 4, h: 2 }, text: "drei\vSpalten", columns: 3 }
        ] } ])
        const doc = await slideDoc(deck, 0)
        const box = shapeNamed(doc, "Box")
        expect(runFacts(box)).toEqual([ "Weit:300:small", " eng:-150:small", "Name\tWert:-:-", "Erste Zeile eingerückt:-:all" ])
        expect(paraFacts(box)).toEqual([ "0:0:", "457200:-228600:1828800/l,4114800/dec", "0:274320:" ])
        const bodyPr = firstElement(box, "a:bodyPr") as Element
        expect([ bodyPr.getAttribute("numCol"), bodyPr.getAttribute("spcCol") ]).toEqual([ "2", "365760" ])
        expect(firstElement(shapeNamed(doc, "Form"), "a:bodyPr")?.getAttribute("numCol")).toBe("3")

        const info = await shapeInfo(deck, "Box")
        expect(info.columns).toBe(2)
        expect(info.columnGap).toBe(0.4)
        /*  PptxGenJS states no bullet on every paragraph of a box  */
        expect(info.paragraphs).toEqual([
            { runs: [ { text: "Weit", charSpacing: 3, caps: "small" }, { text: " eng", charSpacing: -1.5, caps: "small" } ], bullet: false },
            { runs: [ { text: "Name\tWert" } ], bullet: false, indent: 0.5, firstLine: -0.25,
                tabs: [ { pos: 2 }, { pos: 4.5, align: "decimal" } ] },
            { runs: [ { text: "Erste Zeile eingerückt", caps: "all" } ], bullet: false, firstLine: 0.3 }
        ])
        expect((await shapeInfo(deck, "Form")).columns).toBe(3)
    })

    it("el.set and slide.fill write them onto the kept format; columns go back to one", async () => {
        const deck = await freshDeck("text-gap-set.pptx")
        await apply(deck, [ { op: "slide.add", layout: "TITLE_SLIDE", placeholders: { title: { text: "Titel" } } },
            { op: "el.add", slide: "0", elements: [
                { type: "textbox", name: "Box", frame: { x: 1, y: 3, w: 8, h: 2 }, text: [ { text: "alt", size: 20, bold: true } ], columns: 2 } ] } ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "Box", text: TEXT, columns: 1, columnGap: 0.2 },
            { op: "slide.fill", slide: "0", placeholders: { title: { text: [ { text: "Gesperrt", charSpacing: 6, caps: "all" } ] } } } ])
        const doc = await slideDoc(deck, 0)
        const box = shapeNamed(doc, "Box")
        expect(runFacts(box)).toEqual([ "Weit:300:small", " eng:-150:small", "Name\tWert:-:-", "Erste Zeile eingerückt:-:all" ])
        /*  the kept first paragraph's properties stay where a field sets none  */
        expect(elements(box, "a:rPr").map((r) => [ r.getAttribute("sz"), r.getAttribute("b") ])).toEqual(
            [ [ "2000", "1" ], [ "2000", "1" ], [ "2000", "1" ], [ "2000", "1" ] ])
        expect(paraFacts(box).slice(1)).toEqual([ "457200:-228600:1828800/l,4114800/dec", "0:274320:" ])
        const bodyPr = firstElement(box, "a:bodyPr") as Element
        expect([ bodyPr.getAttribute("numCol"), bodyPr.getAttribute("spcCol") ]).toEqual([ null, "182880" ])
        const title = (await stateOf(deck)).slides[0]?.shapes.find((s) => s.placeholderKind === "title")
        expect(title?.paragraphs?.[0]?.runs).toEqual([ { text: "Gesperrt", charSpacing: 6, caps: "all" } ])
        expect((await shapeInfo(deck, "Box")).columns).toBeUndefined()

        /*  `caps: none` and `charSpacing: 0` undo the kept ones  */
        await apply(deck, [ { op: "el.set", slide: "0", name: "Box", text: [ { text: "normal", caps: "none", charSpacing: 0 } ] } ])
        const again = shapeNamed(await slideDoc(deck, 0), "Box")
        expect(runFacts(again)).toEqual([ "normal:0:none" ])
        expect((await shapeInfo(deck, "Box")).paragraphs?.[0]?.runs).toEqual([ { text: "normal", size: 20, bold: true } ])
    })

    it("states caps none and a spacing of 0 on fresh text -- they undo what the text inherits", async () => {
        const deck = await freshDeck("text-gap-none.pptx")
        await apply(deck, [ { op: "slide.add", layout: "TITLE_SLIDE", placeholders: { title: { text: [ { text: "Normal", caps: "none", charSpacing: 0 } ] } } } ])
        const title = elements(await slideDoc(deck, 0), "p:sp").find((sp) => firstElement(sp, "p:ph")?.getAttribute("type") === "ctrTitle"
            || firstElement(sp, "p:ph")?.getAttribute("type") === "title") as Element
        expect(runFacts(title)).toEqual([ "Normal:0:none" ])
    })

    it("a planned element takes columns from el.set; a bullet's hanging indent is no format of its own", async () => {
        const deck = await freshDeck("text-gap-planned.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "el.add", slide: "0", elements: [
            { type: "textbox", name: "Box", frame: { x: 1, y: 1, w: 8, h: 2 }, text: [ { text: "eins", bullet: true }, { text: "zwei", bullet: true } ] } ] },
        { op: "el.set", slide: "0", name: "Box", columns: 2, columnGap: 0.5 } ])
        const info = await shapeInfo(deck, "Box")
        expect([ info.columns, info.columnGap ]).toEqual([ 2, 0.5 ])
        expect(info.paragraphs).toBeUndefined()
    })

    it("fails at plan time on fields an element does not take and names the valid values", async () => {
        const deck = await freshDeck("text-gap-fail.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "el.add", slide: "0", elements: [
            { type: "connector", name: "Linie", from: [ 1, 1 ], to: [ 3, 1 ] } ] } ])
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: "Linie", columns: 2 } ])).toBe("E_SCHEMA")
        const caps = OpsDocumentSchema.safeParse({ ops: [ { op: "el.add", slide: "0", elements: [
            { type: "textbox", frame: { x: 1, y: 1 }, text: [ { text: "x", caps: "upper" } ] } ] } ] })
        expect(caps.success).toBe(false)
        expect(JSON.stringify(caps.error?.issues)).toMatch(/all.*small.*none/)
        const tabs = OpsDocumentSchema.safeParse({ ops: [ { op: "el.add", slide: "0", elements: [
            { type: "textbox", frame: { x: 1, y: 1 }, text: [ { text: "x", tabs: [ { pos: 1, align: "middle" } ] } ] } ] } ] })
        expect(JSON.stringify(tabs.error?.issues)).toMatch(/left.*center.*right.*decimal/)
        const cols = OpsDocumentSchema.safeParse({ ops: [ { op: "el.set", slide: "0", name: "x", columns: 17 } ] })
        expect(cols.success).toBe(false)
    })
})

/**  the date placeholder of a slide: its field types and text  */
const dateFacts = async (deck: string, index: number): Promise<{ fields: (string | null)[], text: string }> => {
    const dt = elements(await slideDoc(deck, index), "p:sp").find((sp) => firstElement(sp, "p:ph")?.getAttribute("type") === "dt")
    if (dt === undefined)
        throw new Error("no date placeholder")
    return { fields: elements(dt, "a:fld").map((f) => f.getAttribute("type")),
        text: elements(dt, "a:t").map((t) => t.textContent).join("") }
}

describe("date format", () => {
    it("sets an updating date's format or a fixed date, and state reads the format back", async () => {
        const deck = await freshDeck("text-gap-date.pptx")
        await apply(deck, [ { op: "slide.add", layout: "CONTENT", date: { format: "datetime4" } },
            { op: "slide.add", layout: "CONTENT", date: { fixed: "1. Dezember 2026" } } ])
        expect((await dateFacts(deck, 0)).fields).toEqual([ "datetime4" ])
        expect(await dateFacts(deck, 1)).toEqual({ fields: [], text: "1. Dezember 2026" })
        const state = await stateOf(deck)
        const dateOf = (i: number): ShapeInfo | undefined => state.slides[i]?.shapes.find((s) => s.placeholderKind === "date")
        expect(dateOf(0)?.dateFormat).toBe("datetime4")
        expect(dateOf(1)?.dateFormat).toBeUndefined()
        expect(dateOf(1)?.text).toBe("1. Dezember 2026")

        /*  the fixed date updates again in a format, the updating one
            becomes fixed  */
        await apply(deck, [ { op: "slide.fill", slide: "1", date: { format: "datetime10" } },
            { op: "slide.fill", slide: "0", date: { fixed: "Q4 2026" } } ])
        expect((await dateFacts(deck, 1)).fields).toEqual([ "datetime10" ])
        expect(await dateFacts(deck, 0)).toEqual({ fields: [], text: "Q4 2026" })
    })

    it("fails at plan time on an unknown format and names the valid ones", () => {
        const bad = OpsDocumentSchema.safeParse({ ops: [ { op: "slide.fill", slide: "0", date: { format: "datetime14" } } ] })
        expect(bad.success).toBe(false)
        expect(JSON.stringify(bad.error?.issues)).toMatch(/datetime1.*datetime13/)
        expect(OpsDocumentSchema.safeParse({ ops: [ { op: "slide.fill", slide: "0", date: { format: "datetime1", fixed: "x" } } ] }).success)
            .toBe(false)
    })
})


describe("capacity of text in columns", () => {
    it("counts a placeholder's columns: short lines fit two columns that overflow one", async () => {
        const deck = await freshDeck("text-gap-capacity.pptx")
        await apply(deck, [ { op: "slide.add", layout: "CONTENT" } ])
        const info = (await readTemplateInfo(await DeckArchive.open(deck))).layouts.find((l) => l.name === "CONTENT")
        const body = info?.placeholders.find((p) => p.kind === "body")
        const lines = body?.capacity?.lines ?? 0
        expect(lines).toBeGreaterThan(2)
        const text = Array.from({ length: lines + 2 }, (_, i) => `Punkt ${i}`).join("\n")
        const fill = { op: "slide.fill", slide: "0", placeholders: { body: { text } } }
        const codes = (warnings: unknown[]): string[] => warnings.map((w) => (w as { code: string }).code)
        expect(codes(await apply(deck, [ fill ]))).toContain("W_TEXT_OVERFLOW")
        /*  two columns set in the same document, then on the slide  */
        const name = (await stateOf(deck)).slides[0]?.shapes.find((s) => s.placeholderIdx === body?.idx)?.name as string
        expect(codes(await apply(deck, [ { op: "el.set", slide: "0", name, columns: 2 }, fill ]))).not.toContain("W_TEXT_OVERFLOW")
        expect(codes(await apply(deck, [ fill ]))).not.toContain("W_TEXT_OVERFLOW")
        /*  long paragraphs wrap in narrower columns: still too much  */
        const long = Array.from({ length: lines + 2 }, () => "Ein sehr langer Absatz ".repeat(6)).join("\n")
        expect(codes(await apply(deck, [ { op: "slide.fill", slide: "0", placeholders: { body: { text: long } } } ]))).toContain("W_TEXT_OVERFLOW")
    })
})
