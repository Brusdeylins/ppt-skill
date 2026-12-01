/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: the focus of a cropped image -- which part of an image
**  stays visible when it covers a frame of another aspect: el.add images
**  (`fit: "crop"`), picture placeholders, el.set `image` and el.set
**  `focus` alone (the picture's image cut anew); keywords and points;
**  `state` reads an off-centre focus back; plan-time errors.
*/

import { beforeEach, describe, expect, it } from "vitest"
import { writeFileSync } from "node:fs"
import path from "node:path"
import type { Element } from "@xmldom/xmldom"
import { firstElement } from "../../src/engine/xml.js"
import { TMP, apply, failure, freshDeck, png, slideDoc, shapeNamed, stateOf } from "../util/elements.js"

let deck: string
const WIDE = path.join(TMP, "focus-wide.png")
const TALL = path.join(TMP, "focus-tall.png")

beforeEach(async () => {
    deck = await freshDeck("crop-focus.pptx")
    writeFileSync(WIDE, png(2000, 1000))
    writeFileSync(TALL, png(1000, 2000))
    await apply(deck, [ { op: "slide.add", layout: "DEFAULT" } ])
})

/**  the crop of a picture on slide 0 (l, t, r, b; "-" for none)  */
const crop = async (name: string, index = 0): Promise<string[]> => {
    const src = firstElement(shapeNamed(await slideDoc(deck, index), name), "a:srcRect") as Element | null
    return [ "l", "t", "r", "b" ].map((a) => src?.getAttribute(a) ?? "-")
}

/**  the shape `state` reads of a picture on slide 0  */
const read = async (name: string, index = 0): Promise<unknown> =>
    (await stateOf(deck)).slides[index]?.shapes.find((s) => s.name === name || s.name.startsWith(`${name}-`))

describe("crop focus", () => {
    it("keeps the part of an el.add image a keyword or point names", async () => {
        const image = (name: string, focus?: unknown): unknown => ({ type: "image", name, path: WIDE, fit: "crop",
            frame: { x: 1, y: 1, w: 2, h: 2 }, ...focus !== undefined && { focus } })
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ image("Mitte"), image("Links", "left"), image("Rechts", "right"),
            image("Punkt", { x: 0.25, y: 0.5 }), image("Oben", "top") ] } ])
        /*  2:1 into 1:1: half the width goes  */
        expect(await crop("Mitte")).toEqual([ "25000", "-", "25000", "-" ])
        expect(await crop("Links")).toEqual([ "-", "-", "50000", "-" ])
        expect(await crop("Rechts")).toEqual([ "50000", "-", "-", "-" ])
        expect(await crop("Punkt")).toEqual([ "12500", "-", "37500", "-" ])
        /*  the cut axis is the width: a vertical focus changes nothing  */
        expect(await crop("Oben")).toEqual([ "25000", "-", "25000", "-" ])
        expect(await read("Mitte")).not.toHaveProperty("focus")
        expect(await read("Punkt")).toMatchObject({ focus: { x: 0.25, y: 0.5 } })
        expect(await read("Links")).toMatchObject({ focus: { x: 0, y: 0.5 } })
    })

    it("crops a picture placeholder at its focus", async () => {
        await apply(deck, [ { op: "slide.add", layout: "PICTURE", placeholders: { image: { image: TALL, focus: "top" } } } ])
        const pic = (await stateOf(deck)).slides[1]?.shapes.find((s) => s.type === "picture")
        expect(pic).toMatchObject({ focus: { x: 0.5, y: 0 } })
        const name = pic?.name as string
        expect((await crop(name, 1))[1]).toBe("-")
        expect((await crop(name, 1))[3]).not.toBe("-")
    })

    it("cuts an existing picture anew: el.set image with a focus, el.set focus alone", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "image", name: "Bild", path: WIDE, fit: "crop",
            frame: { x: 1, y: 1, w: 2, h: 2 } } ] } ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "Bild", focus: "right" } ])
        expect(await crop("Bild")).toEqual([ "50000", "-", "-", "-" ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "Bild", image: TALL, focus: "bottom" } ])
        expect(await crop("Bild")).toEqual([ "-", "50000", "-", "-" ])
        expect(await read("Bild")).toMatchObject({ focus: { x: 0.5, y: 1 } })
        /*  centred again: the focus goes from state  */
        await apply(deck, [ { op: "el.set", slide: "0", name: "Bild", focus: "center" } ])
        expect(await crop("Bild")).toEqual([ "-", "25000", "-", "25000" ])
        expect(await read("Bild")).not.toHaveProperty("focus")
    })

    it("patches a planned image's focus", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "image", name: "Bild", path: WIDE, fit: "crop",
            frame: { x: 1, y: 1, w: 2, h: 2 } } ] }, { op: "el.set", slide: "0", name: "Bild", focus: { x: 1, y: 0.5 } } ])
        expect(await crop("Bild")).toEqual([ "50000", "-", "-", "-" ])
    })

    it("fails at plan time on a focus without a crop and on a non-picture", async () => {
        expect(await failure(deck, [ { op: "el.add", slide: "0", elements: [ { type: "image", path: WIDE, frame: { x: 1, y: 1, w: 2, h: 2 },
            focus: "top" } ] } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.add", slide: "0", elements: [ { type: "image", path: WIDE, fit: "crop",
            frame: { x: 1, y: 1, w: 2, h: 2 }, focus: { x: 2, y: 0 } } ] } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "slide.add", layout: "PICTURE", placeholders: { image: { image: TALL, fit: "contain", focus: "top" } } } ]))
            .toBe("E_SCHEMA")
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "textbox", name: "Text", frame: { x: 1, y: 4, w: 2, h: 1 }, text: "x" } ] } ])
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: "Text", focus: "top" } ])).toBe("E_SCHEMA")
    })
})
