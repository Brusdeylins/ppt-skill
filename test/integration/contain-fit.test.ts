/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: `fit: "contain"` keeps the frame -- the template's picture
**  placeholder or the el.add frame stays exactly as it is -- and fits the
**  whole image inside it with negative `a:srcRect` insets, as PowerPoint's
**  Crop > Fit writes them; the rest of the frame stays empty. An image
**  swap keeps a contained picture contained.
*/

import { beforeAll, describe, expect, it } from "vitest"
import { writeFileSync } from "node:fs"
import path from "node:path"
import type { Element } from "@xmldom/xmldom"
import { DeckArchive, readTemplateInfo } from "../../src/engine/reader.js"
import { inchToEmu, type Frame } from "../../src/core/model.js"
import { elements, firstElement } from "../../src/engine/xml.js"
import { TEMPLATE, TMP, apply, freshDeck, png, shapeOf, slideDoc, stateOf } from "../util/elements.js"

const LANDSCAPE = path.join(TMP, "contain-landscape.png")
const PORTRAIT = path.join(TMP, "contain-portrait.png")
let deck: string
let layoutFrame: Frame

/**  a picture's `a:srcRect` insets (as numbers) and its frame in EMU  */
const fitOf = (pic: Element): { crop: Record<string, number> | null, box: number[] } => {
    const src = firstElement(pic, "a:srcRect")
    const off = firstElement(pic, "a:off")
    const ext = firstElement(pic, "a:ext")
    return {
        crop: src === null ? null
            : Object.fromEntries([ "l", "t", "r", "b" ].filter((a) => src.hasAttribute(a)).map((a) => [ a, Number(src.getAttribute(a)) ])),
        box: [ off?.getAttribute("x"), off?.getAttribute("y"), ext?.getAttribute("cx"), ext?.getAttribute("cy") ].map(Number)
    }
}

/**  the picture of a slide  */
const pictureOn = async (index: number): Promise<Element> =>
    elements(await slideDoc(deck, index), "p:pic")[0] as Element

/**  the letterbox inset per side of an image in a frame (1/1000 %, negative)  */
const pad = (ratio: number): number => Math.round((1 - ratio) / 2 * 100000)

/**  a frame in EMU  */
const emu = (f: { x: number, y: number, w: number, h: number }): number[] =>
    [ inchToEmu(f.x), inchToEmu(f.y), inchToEmu(f.w), inchToEmu(f.h) ]

beforeAll(async () => {
    deck = await freshDeck("contain-fit.pptx")
    writeFileSync(LANDSCAPE, png(1600, 900))
    writeFileSync(PORTRAIT, png(900, 1600))
    const layout = (await readTemplateInfo(await DeckArchive.open(TEMPLATE))).layouts.find((l) => l.name === "PICTURE")
    layoutFrame = layout?.placeholders.find((p) => p.kind === "picture")?.frame as Frame
})

describe("contain keeps the picture placeholder's frame", () => {
    const frameAspect = (): number => inchToEmu(layoutFrame.w) / inchToEmu(layoutFrame.h)

    it("slide.add: a portrait image in the landscape placeholder gets empty bands left and right", async () => {
        await apply(deck, [ { op: "slide.add", layout: "PICTURE",
            placeholders: { image: { image: PORTRAIT, fit: "contain" } } } ])
        const index = (await stateOf(deck)).slides.length - 1
        const { crop, box } = fitOf(await pictureOn(index))
        const side = pad(frameAspect() / (9 / 16))
        expect(side).toBeLessThan(0)
        expect(crop).toEqual({ l: side, r: side })
        expect(box).toEqual(emu(layoutFrame))
        /*  the read model reports the placeholder's frame unchanged  */
        const pic = (await stateOf(deck)).slides[index]?.shapes.find((sh) => sh.type === "picture")
        expect(pic?.frame).toEqual(layoutFrame)
    })

    it("slide.fill: a landscape image wider than the placeholder gets empty bands top and bottom", async () => {
        await apply(deck, [ { op: "slide.add", layout: "PICTURE" } ])
        const state = await stateOf(deck)
        const index = state.slides.length - 1
        await apply(deck, [ { op: "slide.fill", slide: `id:${state.slides[index]?.id}`,
            placeholders: { image: { image: LANDSCAPE, fit: "contain" } } } ])
        const { crop, box } = fitOf(await pictureOn(index))
        const side = pad((16 / 9) / frameAspect())
        expect(side).toBeLessThan(0)
        expect(crop).toEqual({ t: side, b: side })
        expect(box).toEqual(emu(layoutFrame))
    })
})

describe("contain keeps the el.add frame", () => {
    beforeAll(async () => {
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" } ])
    })

    it("letterboxes a portrait image in a landscape frame left and right", async () => {
        const frame = { x: 1, y: 1, w: 4, h: 3 }
        await apply(deck, [ { op: "el.add", slide: `index:${(await stateOf(deck)).slides.length - 1}`,
            elements: [ { type: "image", name: "Portrait", frame, path: PORTRAIT, fit: "contain" } ] } ])
        const side = pad((4 / 3) / (9 / 16))
        expect(fitOf((await shapeOf(deck, "Portrait")).shape)).toEqual({ crop: { l: side, r: side }, box: emu(frame) })
    })

    it("letterboxes a landscape image in a portrait frame top and bottom", async () => {
        const frame = { x: 6, y: 1, w: 2, h: 4 }
        await apply(deck, [ { op: "el.add", slide: `index:${(await stateOf(deck)).slides.length - 1}`,
            elements: [ { type: "image", name: "Landscape", frame, path: LANDSCAPE, fit: "contain" } ] } ])
        const side = pad((16 / 9) / (2 / 4))
        expect(fitOf((await shapeOf(deck, "Landscape")).shape)).toEqual({ crop: { t: side, b: side }, box: emu(frame) })
    })

    it("keeps a contained picture contained when its image is swapped", async () => {
        await apply(deck, [ { op: "el.set", slide: `index:${(await stateOf(deck)).slides.length - 1}`,
            name: "Landscape", image: PORTRAIT } ])
        /*  the portrait image is still wider than the narrow frame  */
        const side = pad((9 / 16) / (2 / 4))
        expect(side).toBeLessThan(0)
        expect(fitOf((await shapeOf(deck, "Landscape")).shape))
            .toEqual({ crop: { t: side, b: side }, box: emu({ x: 6, y: 1, w: 2, h: 4 }) })
    })
})
