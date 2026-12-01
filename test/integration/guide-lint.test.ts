/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: the guide lint (W_OFF_GUIDE). On a deck whose master
**  carries drawing guides (p15:sldGuideLst), an el.add element or an
**  el.set frame change warns when an edge leaves the content area or lies
**  near but not on a guide; elements at the back, lines, connectors and
**  full-bleed elements are exempt, --strict escalates, a deck without
**  guides never warns. The fixture has no guides: the test writes them
**  into a copy of its master.
*/

import { beforeAll, describe, expect, it } from "vitest"
import { readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import JSZip from "jszip"
import { executeOps } from "../../src/commands/apply.js"
import { PptcError } from "../../src/infra/errors.js"
import { DeckArchive, readTemplateInfo } from "../../src/engine/reader.js"
import { OPTS, TMP, apply, freshDeck, png, stateOf } from "../util/elements.js"

const MASTER = "ppt/slideMasters/slideMaster1.xml"
const IMAGE = path.join(TMP, "guide-image.png")
let guided: string
let plain: string

/**  a drawing guide as PowerPoint writes it (with its colour: without
     one PowerPoint repairs the deck)  */
const guide = (id: number, pos: number, horz = false): string =>
    `<p15:guide id="${id}"${horz ? " orient=\"horz\"" : ""} pos="${pos}"><p15:clr><a:srgbClr val="FBAE40"/></p15:clr></p15:guide>`

/*  guides in 1/8 pt (inch * 576): vertical 0.75" / 4.75" / 9.25",
    horizontal 1.75" / 6.75" -- the content area (the CONTENT body
    0.5/1.75/9 x 4.95) snaps to 0.75/1.75 - 9.25/6.75  */
const GUIDES = "<p:extLst><p:ext uri=\"{27BBF7A9-308A-43DC-89C8-2F10F3537804}\">"
    + "<p15:sldGuideLst xmlns:p15=\"http://schemas.microsoft.com/office/powerpoint/2012/main\">"
    + guide(1, 432) + guide(2, 2736) + guide(3, 5328) + guide(4, 1008, true) + guide(5, 3888, true)
    + "</p15:sldGuideLst></p:ext></p:extLst>"

/**  a deck from the fixture with the guides above in its master  */
const guidedDeck = async (name: string): Promise<string> => {
    const deck = await freshDeck(name)
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const xml = await (zip.file(MASTER) as JSZip.JSZipObject).async("string")
    zip.file(MASTER, xml.replace("</p:sldMaster>", `${GUIDES}</p:sldMaster>`))
    writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
    return deck
}

type Warning = { code: string, element?: string, edges?: { edge: string, at: number, snapTo: number, outside: boolean }[], message: string }

/**  the W_OFF_GUIDE warnings of an apply  */
const offGuide = (warnings: unknown[]): Warning[] =>
    (warnings as Warning[]).filter((w) => w.code === "W_OFF_GUIDE")

/**  add elements on a fresh blank slide of a deck  */
const addOnNewSlide = async (deck: string, elements: unknown[]): Promise<Warning[]> => {
    await apply(deck, [ { op: "slide.add", layout: "DEFAULT" } ])
    const index = (await stateOf(deck)).slides.length - 1
    return offGuide(await apply(deck, [ { op: "el.add", slide: `index:${index}`, elements } ]))
}

const box = (x: number, y: number, w: number, h: number, extra: Record<string, unknown> = {}): unknown =>
    ({ type: "textbox", name: "Box", frame: { x, y, w, h }, text: "Text", ...extra })

beforeAll(async () => {
    writeFileSync(IMAGE, png(1600, 900))
    guided = await guidedDeck("guide-lint.pptx")
    plain = await freshDeck("guide-lint-plain.pptx")
})

describe("W_OFF_GUIDE", () => {
    it("reads the synthetic guides and the guide-aligned content area", async () => {
        const info = await readTemplateInfo(await DeckArchive.open(guided))
        expect(info.guides).toEqual({ horizontal: [ 1.75, 6.75 ], vertical: [ 0.75, 4.75, 9.25 ] })
        expect(info.contentArea).toEqual({ x: 0.75, y: 1.75, w: 8.5, h: 5 })
    })

    it("reads the guides of a master by the presentation's master list, whatever its part name", async () => {
        const renamed = await guidedDeck("guide-lint-renamed.pptx")
        const zip = await JSZip.loadAsync(readFileSync(renamed))
        for (const name of Object.keys(zip.files).filter((f) => /slideMaster1\.xml(\.rels)?$/.test(f))) {
            zip.file(name.replace("slideMaster1.xml", "slideMaster7.xml"), await (zip.file(name) as JSZip.JSZipObject).async("nodebuffer"))
            zip.remove(name)
        }
        for (const name of Object.keys(zip.files).filter((f) => /\.rels$|^\[Content_Types\]\.xml$/.test(f)))
            zip.file(name, (await (zip.file(name) as JSZip.JSZipObject).async("string")).replaceAll("slideMaster1.xml", "slideMaster7.xml"))
        writeFileSync(renamed, await zip.generateAsync({ type: "nodebuffer" }))
        const info = await readTemplateInfo(await DeckArchive.open(renamed))
        expect(info.guides).toEqual({ horizontal: [ 1.75, 6.75 ], vertical: [ 0.75, 4.75, 9.25 ] })
        expect(await addOnNewSlide(renamed, [ box(0.9, 1.75, 3.85, 1) ])).toHaveLength(1)
    })

    it("warns for an edge near but not on a guide, naming the guide to snap to", async () => {
        const warnings = await addOnNewSlide(guided, [ box(0.9, 1.75, 3.85, 1) ])
        expect(warnings).toHaveLength(1)
        expect(warnings[0]?.element).toBe("Box")
        expect(warnings[0]?.edges).toEqual([ { edge: "left", at: 0.9, snapTo: 0.75, outside: false } ])
        expect(warnings[0]?.message).toContain("left edge at 0.9\"")
        expect(warnings[0]?.message).toContain("snap it to 0.75\"")
    })

    it("does not warn for edges on the guides (a textbox's inner margin does not count)", async () => {
        expect(await addOnNewSlide(guided, [ box(0.75, 1.75, 4, 1), box(4.75, 3, 4.5, 1, { name: "Right", margin: 0.1 }) ]))
            .toEqual([])
    })

    it("leaves gutters around inner guides alone, a near miss of a content-area edge still warns", async () => {
        /*  two columns around the centre guide 4.75" with a 0.3" gutter  */
        expect(await addOnNewSlide(guided, [ box(0.75, 1.75, 3.85, 1, { name: "Left" }),
            box(4.9, 1.75, 4.35, 1, { name: "Right" }) ])).toEqual([])
        const warnings = await addOnNewSlide(guided, [ box(0.75, 3, 8.35, 1) ])
        expect(warnings.map((w) => w.edges)).toEqual([ [ { edge: "right", at: 9.1, snapTo: 9.25, outside: false } ] ])
    })

    it("never snaps a narrow element's edge onto the guide its other edge lies on", async () => {
        /*  a bracket 0.2" wide ending on the right content-area edge  */
        expect(await addOnNewSlide(guided, [ box(9.05, 3, 0.2, 1, { name: "Bracket" }) ])).toEqual([])
    })

    it("never advises a narrow element to snap both edges of an axis onto one line", async () => {
        /*  around the content area's left edge 0.75": the edge leaving
            the content area says where the element goes, else the nearer  */
        const outside = await addOnNewSlide(guided, [ box(0.6, 3, 0.3, 1, { name: "Tick" }) ])
        expect(outside.map((w) => w.edges)).toEqual([ [ { edge: "left", at: 0.6, snapTo: 0.75, outside: true } ] ])
        const near = await addOnNewSlide(guided, [ box(0.8, 3, 0.1, 1, { name: "Tick" }) ])
        expect(near.map((w) => w.edges)).toEqual([ [ { edge: "left", at: 0.8, snapTo: 0.75, outside: false } ] ])
        const nearer = await addOnNewSlide(guided, [ box(0.85, 3, 0.1, 1, { name: "Tick" }) ])
        expect(nearer.map((w) => w.edges)).toEqual([ [ { edge: "left", at: 0.85, snapTo: 0.75, outside: false } ] ])
    })

    it("allows an element inside a guide band outside the content area", async () => {
        const banded = await freshDeck("guide-lint-band.pptx")
        const zip = await JSZip.loadAsync(readFileSync(banded))
        const xml = await (zip.file(MASTER) as JSZip.JSZipObject).async("string")
        /*  an extra horizontal guide at 7.0": a band 6.75"-7.0" below the content area  */
        zip.file(MASTER, xml.replace("</p:sldMaster>", GUIDES.replace("</p15:sldGuideLst>",
            `${guide(6, 4032, true)}</p15:sldGuideLst>`) + "</p:sldMaster>"))
        writeFileSync(banded, await zip.generateAsync({ type: "nodebuffer" }))
        expect(await addOnNewSlide(banded, [ box(0.75, 6.8, 4, 0.2, { name: "Note" }) ])).toEqual([])
        /*  crossing the band's lower guide leaves it: the bottom edge says
            where it goes (the top's near miss of the same guide would
            squeeze it to nothing)  */
        const warnings = await addOnNewSlide(banded, [ box(0.75, 6.8, 4, 0.4, { name: "Tall" }) ])
        expect(warnings.map((w) => w.edges?.map((e) => [ e.edge, e.outside, e.snapTo ]))).toEqual([ [ [ "bottom", true, 6.75 ] ] ])
    })

    it("does not warn for edges clearly away from every guide", async () => {
        expect(await addOnNewSlide(guided, [ box(2, 3, 1.5, 1) ])).toEqual([])
    })

    it("warns for an edge outside the content area", async () => {
        const warnings = await addOnNewSlide(guided, [ box(4.75, 1.2, 4.75, 1) ])
        expect(warnings).toHaveLength(1)
        expect(warnings[0]?.edges).toEqual([
            { edge: "right", at: 9.5, snapTo: 9.25, outside: true },
            { edge: "top", at: 1.2, snapTo: 1.75, outside: true }
        ])
        expect(warnings[0]?.message).toContain("leaves the content area")
    })

    it("exempts back panels, lines, connectors and full-bleed elements", async () => {
        expect(await addOnNewSlide(guided, [
            { type: "shape", name: "Panel", shape: "rect", frame: { x: 0.9, y: 1.9, w: 3, h: 2 }, fill: "EEEEEE", zOrder: "back" },
            { type: "shape", name: "Rule", shape: "line", frame: { x: 0.9, y: 4.5, w: 3, h: 0.01 }, border: "000000" },
            { type: "connector", name: "Link", from: [ 0.9, 5 ], to: [ 4.6, 5 ] },
            { type: "image", name: "Bleed", frame: { x: 0, y: 0, w: 13.33, h: 7.5 }, path: IMAGE, zOrder: "back" },
            { type: "image", name: "Side", frame: { x: 6.5, y: 1.9, w: 6.83, h: 3 }, path: IMAGE }
        ])).toEqual([])
    })

    it("checks el.set frame changes of existing and planned elements", async () => {
        await addOnNewSlide(guided, [ box(0.75, 1.75, 4, 1, { name: "Existing" }) ])
        const index = (await stateOf(guided)).slides.length - 1
        const moved = offGuide(await apply(guided, [
            { op: "el.set", slide: `index:${index}`, name: "Existing", frame: { x: 0.85 } },
            { op: "el.add", slide: `index:${index}`, elements: [ box(4.75, 3, 4.5, 1, { name: "Planned" }) ] },
            { op: "el.set", slide: `index:${index}`, name: "Planned", frame: { w: 4.4 } }
        ]))
        expect(moved.map((w) => [ w.element?.replace(/-[0-9a-f-]+$/, ""), w.edges?.map((e) => e.edge) ])).toEqual([
            [ "Existing", [ "left" ] ],
            [ "Planned", [ "right" ] ]
        ])
        expect(offGuide(await apply(guided, [
            { op: "el.set", slide: `index:${index}`, name: "Existing", frame: { x: 0.75 } },
            { op: "el.set", slide: `index:${index}`, name: "Planned", frame: { x: 0.9 }, zOrder: "back" }
        ]))).toEqual([])
    })

    it("fails the apply under --strict", async () => {
        await apply(guided, [ { op: "slide.add", layout: "DEFAULT" } ])
        const index = (await stateOf(guided)).slides.length - 1
        const err = await executeOps(guided, { ops: [ { op: "el.add", slide: `index:${index}`,
            elements: [ box(0.9, 1.75, 3.85, 1) ] } ] } as never, { ...OPTS, strict: true }).catch((e: unknown) => e)
        expect(err).toBeInstanceOf(PptcError)
        expect((err as PptcError).code).toBe("E_LINT")
    })

    it("never warns on a deck without guides", async () => {
        expect(await addOnNewSlide(plain, [ box(0.9, 1.2, 3.85, 1), box(4.75, 3, 9, 1, { name: "Wide" }) ])).toEqual([])
    })
})
