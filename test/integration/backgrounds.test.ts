/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: slide backgrounds -- slide.add/slide.fill `background` as
**  a colour, a picture (cropped to the slide's aspect at a focus,
**  stretched, tiled), a linear or radial gradient (theme colours) and
**  "layout" (the slide's own background goes); the picture's media part
**  and relationship, the old picture's going; `state` reads the form
**  back; plan-time errors.
*/

import { beforeEach, describe, expect, it } from "vitest"
import { readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import JSZip from "jszip"
import type { Element } from "@xmldom/xmldom"
import { elements, firstElement } from "../../src/engine/xml.js"
import { executeOps } from "../../src/commands/apply.js"
import { PptcError } from "../../src/infra/errors.js"
import { OPTS, TMP, apply, failure, freshDeck, png, slideDoc, stateOf } from "../util/elements.js"

let deck: string
const WIDE = path.join(TMP, "bg-wide.png")
const TALL = path.join(TMP, "bg-tall.png")

beforeEach(async () => {
    deck = await freshDeck("backgrounds.pptx")
    writeFileSync(WIDE, png(3200, 900))
    writeFileSync(TALL, png(900, 1600))
    await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "slide.add", layout: "DEFAULT" } ])
})

/**  the background of slide 0 as `state` reads it  */
const background = async (index = 0): Promise<unknown> => (await stateOf(deck)).slides[index]?.background

/**  the `p:bg` of a slide  */
const bgOf = async (index = 0): Promise<Element | null> => firstElement((await slideDoc(deck, index)).documentElement as Element, "p:bg")

/**  the media parts of the deck  */
const media = async (): Promise<string[]> =>
    Object.keys((await JSZip.loadAsync(readFileSync(deck))).files).filter((f) => f.startsWith("ppt/media/") && !f.endsWith("/")).sort()

describe("slide backgrounds", () => {
    it("crops a picture to the slide at a focus, stretches and tiles it", async () => {
        await apply(deck, [ { op: "slide.fill", slide: "0", background: { image: WIDE } },
            { op: "slide.fill", slide: "1", background: { image: WIDE, focus: "left" } } ])
        const src = async (i: number): Promise<(string | null)[]> => {
            const rect = firstElement(await bgOf(i) as Element, "a:srcRect")
            return [ "l", "t", "r", "b" ].map((a) => rect?.getAttribute(a) ?? null)
        }
        /*  3200x900 on a 16:9 slide (13.333x7.5): about 1600 px wide is
            shown -- centred, or from the left edge  */
        const [ l, t, r, b ] = await src(0)
        expect([ t, b ]).toEqual([ null, null ])
        expect(l).toBe(r)
        expect(Math.abs(Number(l) - 25000)).toBeLessThan(10)
        const left = await src(1)
        expect([ left[0], left[1], left[3] ]).toEqual([ null, null, null ])
        expect(Math.abs(Number(left[2]) - 2 * Number(l))).toBeLessThanOrEqual(1)
        expect(await background(0)).toEqual({ image: expect.stringMatching(/^image\d+\.png$/), fit: "crop" })
        expect(await background(1)).toEqual({ image: expect.stringMatching(/^image\d+\.png$/), fit: "crop", focus: { x: 0, y: 0.5 } })
        await apply(deck, [ { op: "slide.fill", slide: "0", background: { image: TALL, fit: "stretch" } },
            { op: "slide.fill", slide: "1", background: { image: TALL, fit: "tile" } } ])
        expect(firstElement(await bgOf(0) as Element, "a:stretch")).not.toBeNull()
        expect(firstElement(await bgOf(1) as Element, "a:tile")).not.toBeNull()
        expect(await background(0)).toMatchObject({ fit: "stretch" })
        expect(await background(1)).toMatchObject({ fit: "tile" })
        /*  the replaced pictures went  */
        expect(await media()).toHaveLength(2)
    })

    it("writes linear and radial gradients in theme colours and reads them back", async () => {
        await apply(deck, [ { op: "slide.fill", slide: "0", background: { gradient: { stops: [ { color: "accent1" }, { color: "1F4E79" } ] } } },
            { op: "slide.fill", slide: "1", background: { gradient: { type: "radial", stops: [ { color: "lt1", pos: 0 }, { color: "accent2", pos: 30 },
                { color: "dk2", pos: 100 } ] } } } ])
        const bg = await bgOf(0) as Element
        expect(elements(bg, "a:gs").map((g) => g.getAttribute("pos"))).toEqual([ "0", "100000" ])
        expect(firstElement(bg, "a:schemeClr")?.getAttribute("val")).toBe("accent1")
        expect(firstElement(bg, "a:lin")?.getAttribute("ang")).toBe("5400000")
        expect(await background(0)).toEqual({ gradient: { stops: [ { color: expect.stringMatching(/^[0-9A-F]{6}$/), pos: 0 },
            { color: "1F4E79", pos: 100 } ] } })
        expect(await background(1)).toMatchObject({ gradient: { type: "radial", stops: [ { pos: 0 }, { pos: 30 }, { pos: 100 } ] } })
        await apply(deck, [ { op: "slide.fill", slide: "0", background: { gradient: { angle: 45, stops: [ { color: "FFFFFF" },
            { color: "000000" } ] } } } ])
        expect(await background(0)).toEqual({ gradient: { angle: 45, stops: [ { color: "FFFFFF", pos: 0 }, { color: "000000", pos: 100 } ] } })
    })

    it("goes back to the layout's background and reads a colour", async () => {
        await apply(deck, [ { op: "slide.fill", slide: "0", background: { image: WIDE } }, { op: "slide.fill", slide: "1", background: { color: "1F4E79" } } ])
        expect(await background(1)).toEqual({ color: "1F4E79" })
        await apply(deck, [ { op: "slide.fill", slide: "0", background: "layout" }, { op: "slide.fill", slide: "1", background: "layout" } ])
        expect(await bgOf(0)).toBeNull()
        expect(await bgOf(1)).toBeNull()
        expect(await background(0)).toBeUndefined()
        expect(await media()).toEqual([])
    })

    it("sets a picture background on a new slide, the last background of the document counts", async () => {
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT", ref: "n", background: { color: "accent1" } },
            { op: "slide.fill", slide: "$n", background: { image: TALL, focus: { x: 0.5, y: 0 } } } ])
        expect(await background(2)).toEqual({ image: expect.any(String), fit: "crop", focus: { x: 0.5, y: 0 } })
        expect(await media()).toHaveLength(1)
    })

    it("fails at plan time on a focus without a crop, an SVG, a missing file and an unknown type -- under --dry-run too", async () => {
        expect(await failure(deck, [ { op: "slide.fill", slide: "0", background: { image: WIDE, fit: "tile", focus: "top" } } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "slide.fill", slide: "0", background: { image: WIDE, focus: "middle" } } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "slide.fill", slide: "0", background: { gradient: { stops: [ { color: "FFFFFF" } ] } } } ]))
            .toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "slide.fill", slide: "0", background: { gradient: { stops: [ { color: "FFFFFF", pos: 50 },
            { color: "000000", pos: 20 } ] } } } ])).toBe("E_SCHEMA")
        const svg = path.join(TMP, "bg.svg")
        writeFileSync(svg, "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"10\" height=\"10\"/>")
        expect(await failure(deck, [ { op: "slide.fill", slide: "0", background: { image: svg } } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "slide.fill", slide: "0", background: { image: path.join(TMP, "nope.png") } } ])).toBe("E_FILE")
        /*  checked at plan time: --dry-run already reports it  */
        const dry = async (ops: unknown[]): Promise<string | null> => await executeOps(deck, { ops } as never, { ...OPTS, dryRun: true })
            .then(() => null, (err: unknown) => err instanceof PptcError ? err.code : String(err))
        expect(await dry([ { op: "slide.fill", slide: "0", background: { image: path.join(TMP, "nope.png") } } ])).toBe("E_FILE")
        const odd = path.join(TMP, "bg.xyz")
        writeFileSync(odd, png(10, 10))
        expect(await dry([ { op: "slide.fill", slide: "0", background: { image: odd } } ])).toBe("E_SCHEMA")
    })
})
