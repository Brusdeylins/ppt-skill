/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: speaker notes as rich text -- paragraphs and runs in the
**  form shape text takes (bold, italic, colour, bullets, levels): written
**  by slide.add and slide.fill, read back by `state` as `notesParagraphs`
**  next to the plain `notes` (plain notes read as before), passed back
**  unchanged; anim.explain keeps the format of the paragraphs it does not
**  manage, text.replace replaces in them.
*/

import { describe, expect, it } from "vitest"
import { readFileSync } from "node:fs"
import JSZip from "jszip"
import type { ParaInfo } from "../../src/core/model.js"
import { elements, firstElement, parseXml } from "../../src/engine/xml.js"
import { apply, freshDeck, stateOf } from "../util/elements.js"

const NOTES = [
    { runs: [ { text: "Wichtig", bold: true }, { text: " und danach" } ] },
    { text: "Erster Punkt", bullet: true },
    { text: "Unterpunkt", bullet: true, level: 1 },
    { text: "Rot und kursiv", color: "C00000", italic: true }
]

/**  the notes body paragraphs of a slide's notes part as XML facts:
     level, bullet, the runs' bold/italic  */
const notesXml = async (deck: string, index: number): Promise<string[]> => {
    const state = await stateOf(deck)
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const rels = await (zip.file((state.slides[index]?.part ?? "").replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels")) as JSZip.JSZipObject)
        .async("string")
    const target = /notesSlides\/(notesSlide\d+\.xml)/.exec(rels)?.[1] ?? ""
    const doc = parseXml(await (zip.file(`ppt/notesSlides/${target}`) as JSZip.JSZipObject).async("string"))
    const body = elements(doc, "p:sp").find((sp) => firstElement(sp, "p:ph")?.getAttribute("type") === "body") as NonNullable<unknown>
    return elements(body as never, "a:p").map((p) => {
        const pPr = firstElement(p, "a:pPr")
        return [ pPr?.getAttribute("lvl") ?? "-", pPr !== null && firstElement(pPr, "a:buChar") !== null ? "bullet" : "-",
            ...elements(p, "a:rPr").map((r) => `${r.getAttribute("b") ?? ""}${r.getAttribute("i") ?? ""}`) ].join(":")
    })
}

describe("rich speaker notes", () => {
    it("writes paragraphs and runs and reads them back next to the plain text", async () => {
        const deck = await freshDeck("notes-rich.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT", notes: NOTES }, { op: "slide.add", layout: "DEFAULT", notes: "nur\nText" } ])
        const state = await stateOf(deck)
        expect(state.slides[0]?.notes).toBe("Wichtig und danach\nErster Punkt\nUnterpunkt\nRot und kursiv")
        expect(state.slides[0]?.notesParagraphs).toEqual([
            { runs: [ { text: "Wichtig", bold: true }, { text: " und danach" } ] },
            { runs: [ { text: "Erster Punkt" } ], bullet: true },
            { runs: [ { text: "Unterpunkt" } ], bullet: true, level: 1 },
            { runs: [ { text: "Rot und kursiv", italic: true, color: "C00000" } ] }
        ])
        expect(await notesXml(deck, 0)).toEqual([ "-:-:1:", "-:bullet:", "1:bullet:", "-:-:1" ])
        /*  plain notes stay plain  */
        expect(state.slides[1]?.notes).toBe("nur\nText")
        expect(state.slides[1]?.notesParagraphs).toBeUndefined()

        /*  what state reads passes back unchanged  */
        await apply(deck, [ { op: "slide.fill", slide: "1", notes: state.slides[0]?.notesParagraphs } ])
        expect((await stateOf(deck)).slides[1]?.notesParagraphs).toEqual(state.slides[0]?.notesParagraphs)
    })

    it("anim.explain keeps the format of the paragraphs it does not manage; text.replace replaces in them", async () => {
        const deck = await freshDeck("notes-rich-explain.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT", notes: NOTES },
            { op: "el.add", slide: "0", elements: [ { type: "shape", name: "Box", shape: "rect", frame: { x: 1, y: 1, w: 2, h: 1 } } ] } ])
        await apply(deck, [ { op: "text.replace", slide: "0", find: "Punkt", replace: "Schritt", wholeWord: true, notes: true },
            { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "Box" ], say: "Die Box erscheint." } ] } ])
        const paras = (await stateOf(deck)).slides[0]?.notesParagraphs as ParaInfo[]
        expect(paras.map((p) => p.runs.map((r) => r.text).join(""))).toEqual(
            [ "Wichtig und danach", "Erster Schritt", "Unterpunkt", "Rot und kursiv", "[1] Die Box erscheint." ])
        expect(paras[0]?.runs[0]).toEqual({ text: "Wichtig", bold: true })
        expect(paras[2]).toMatchObject({ bullet: true, level: 1 })

        /*  a re-run replaces its own paragraph, the others keep their format  */
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "Box" ], say: "Neu." } ] } ])
        const again = (await stateOf(deck)).slides[0]
        expect(again?.notes).toBe("Wichtig und danach\nErster Schritt\nUnterpunkt\nRot und kursiv\n[1] Neu.")
        expect(again?.notesParagraphs?.[3]?.runs[0]).toEqual({ text: "Rot und kursiv", italic: true, color: "C00000" })
    })
})
