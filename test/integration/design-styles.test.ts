/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: the design fields and styles of free elements -- gradient
**  fills and outlines (per-stop transparency), shadow and glow, the corner
**  radius of rounded shapes, gradient text; the styles `card`, `pill`,
**  `glass` and `heading-rule` built from theme colours only, the fields
**  given beside a style winning; the deck's default style
**  (`pptcDesignStyle`) for new shapes; el.set on existing and planned
**  elements; `state` reading all of it back in the form the ops take.
*/

import { beforeEach, describe, expect, it } from "vitest"
import type { Element } from "@xmldom/xmldom"
import { childrenOf, elements, firstElement } from "../../src/engine/xml.js"
import { verifyFile } from "../../src/engine/verify.js"
import type { ShapeInfo } from "../../src/core/model.js"
import { apply, attrs, failure, freshDeck, shapeOf, slideDoc, stateOf } from "../util/elements.js"

let deck: string

beforeEach(async () => {
    deck = await freshDeck("design-styles.pptx")
    await apply(deck, [ { op: "slide.add", layout: "DEFAULT", ref: "s" } ])
})

/**  the element a name prefix names on the last slide, as `state` reads it  */
const read = async (name: string): Promise<ShapeInfo> => {
    const shape = (await stateOf(deck)).slides.at(-1)?.shapes.find((sh) => sh.name.startsWith(`${name}-`))
    if (shape === undefined)
        throw new Error(`no element '${name}'`)
    return shape
}

/**  the direct child of an element's shape properties  */
const spPrChild = (shape: Element, tag: string): Element | null =>
    childrenOf(firstElement(shape, "p:spPr"), [ tag ])[0] ?? null

/**  the theme colour slots of a fill's stops and their positions  */
const stopsOf = (fill: Element | null): string[] =>
    (fill === null ? [] : elements(fill, "a:gs")).map((gs) => `${gs.getAttribute("pos")}:${firstElement(gs, "a:schemeClr")?.getAttribute("val")}`
        + `:${firstElement(gs, "a:alpha")?.getAttribute("val") ?? "-"}`)

describe("design fields", () => {
    it("writes a gradient fill: stops spread, per-stop transparency, angle -- read back as given", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "G", frame: { x: 1, y: 1, w: 3, h: 2 },
            fill: { gradient: { stops: [ { color: "accent1" }, { color: "accent2", transparency: 50 }, { color: "accent3", pos: 90 } ],
                angle: 30 } } } ] } ])
        const { shape } = await shapeOf(deck, "G")
        const fill = spPrChild(shape, "a:gradFill")
        expect(stopsOf(fill)).toEqual([ "0:accent1:-", "45000:accent2:50000", "90000:accent3:-" ])
        expect(attrs(shape, "a:lin", "ang")).toEqual([ "1800000" ])
        expect(spPrChild(shape, "a:solidFill")).toBeNull()
        const g = await read("G")
        expect(g.fill).toEqual({ gradient: { stops: [ { color: "4F81BD", pos: 0 }, { color: "C0504D", pos: 45, transparency: 50 },
            { color: "9BBB59", pos: 90 } ], angle: 30 } })
        expect(await verifyFile(deck)).toEqual([])
    })

    it("writes a radial gradient and a gradient outline of a shape and of a glued connector", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "ellipse", name: "R", frame: { x: 1, y: 1, w: 2, h: 2 },
                fill: { gradient: { stops: [ { color: "lt1" }, { color: "accent1" } ], type: "radial" } },
                border: { gradient: { stops: [ { color: "accent1" }, { color: "accent2" } ], angle: 0 } }, borderPt: 3 },
            { type: "shape", shape: "rect", name: "B", frame: { x: 6, y: 1, w: 2, h: 2 } },
            { type: "connector", name: "C", from: { el: "R" }, to: { el: "B" },
                color: { gradient: { stops: [ { color: "accent1" }, { color: "accent2", transparency: 80 } ], angle: 0 } } } ] } ])
        const { shape } = await shapeOf(deck, "R")
        expect(attrs(spPrChild(shape, "a:gradFill") as Element, "a:path", "path")).toEqual([ "circle" ])
        expect(stopsOf(childrenOf(spPrChild(shape, "a:ln"), [ "a:gradFill" ])[0] ?? null)).toEqual([ "0:accent1:-", "100000:accent2:-" ])
        expect(spPrChild(shape, "a:ln")?.getAttribute("w")).toBe("38100")
        const conn = (await shapeOf(deck, "C")).shape
        expect(conn.nodeName).toBe("p:cxnSp")
        expect(stopsOf(childrenOf(spPrChild(conn, "a:ln"), [ "a:gradFill" ])[0] ?? null)).toEqual([ "0:accent1:-", "100000:accent2:20000" ])
        expect((await read("R")).fill).toEqual({ gradient: { stops: [ { color: "FFFFFF", pos: 0 }, { color: "4F81BD", pos: 100 } ], type: "radial" } })
        expect((await read("C")).border).toEqual({ gradient: { stops: [ { color: "4F81BD", pos: 0 }, { color: "C0504D", pos: 100, transparency: 80 } ],
            angle: 0 } })
    })

    it("writes a soft shadow, a shadow of its own and a glow from the theme", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "rect", name: "S", frame: { x: 1, y: 1, w: 2, h: 1 }, fill: "accent1", shadow: "soft" },
            { type: "textbox", name: "T", frame: { x: 4, y: 1, w: 2, h: 1 }, text: "x", shadow: { blurPt: 12, angle: 90, color: "accent2" },
                glow: { sizePt: 5 } } ] } ])
        const s = (await shapeOf(deck, "S")).shape
        const shdw = firstElement(s, "a:outerShdw") as Element
        expect([ shdw.getAttribute("blurRad"), shdw.getAttribute("dist"), shdw.getAttribute("dir") ]).toEqual([ "76200", "38100", "2700000" ])
        expect(firstElement(shdw, "a:schemeClr")?.getAttribute("val")).toBe("dk1")
        expect(firstElement(shdw, "a:alpha")?.getAttribute("val")).toBe("40000")
        const t = (await shapeOf(deck, "T")).shape
        /*  the effect list in schema order: the glow before the shadow  */
        expect(childrenOf(firstElement(t, "a:effectLst"), undefined).map((e) => e.nodeName)).toEqual([ "a:glow", "a:outerShdw" ])
        expect(firstElement(t, "a:glow")?.getAttribute("rad")).toBe("63500")
        expect(firstElement(firstElement(t, "a:glow") as Element, "a:schemeClr")?.getAttribute("val")).toBe("accent1")
        expect((await read("T")).shadow).toEqual({ blurPt: 12, distPt: 3, angle: 90, color: "C0504D", transparency: 60 })
        expect((await read("T")).glow).toEqual({ color: "4F81BD", sizePt: 5, transparency: 60 })
    })

    it("rounds a rounded shape by a fixed radius (full: a pill) and rejects a radius on other shapes", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "roundRect", name: "A", frame: { x: 1, y: 1, w: 4, h: 2 }, radius: 0.2 },
            { type: "shape", shape: "round2SameRect", name: "B", frame: { x: 1, y: 4, w: 1, h: 1 }, radius: "full" } ] } ])
        const a = (await shapeOf(deck, "A")).shape
        expect(attrs(a, "a:gd", "fmla")).toEqual([ "val 10000" ])
        /*  PowerPoint repairs a round2SameRect with adj1 but no adj2  */
        expect(attrs((await shapeOf(deck, "B")).shape, "a:gd", "name")).toEqual([ "adj1", "adj2" ])
        expect(attrs((await shapeOf(deck, "B")).shape, "a:gd", "fmla")).toEqual([ "val 50000", "val 0" ])
        expect((await read("A")).radius).toBe(0.2)
        expect((await read("B")).radius).toBe("full")
        expect(await failure(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "rect", frame: { x: 1, y: 1, w: 1, h: 1 }, radius: 0.1 } ] } ])).toBe("E_SCHEMA")
    })

    it("fills text with a gradient: a textbox run, a title placeholder, a table cell -- never with a colour beside it", async () => {
        const grad = { stops: [ { color: "accent1" }, { color: "accent2" } ], angle: 0 }
        await apply(deck, [ { op: "slide.fill", slide: "0", layout: "CONTENT", placeholders: { title: { text: [ { text: "Title", gradient: grad } ] } } },
            { op: "el.add", slide: "0", elements: [
                { type: "textbox", name: "T", frame: { x: 1, y: 2, w: 4, h: 1 },
                    text: [ { color: "accent3", runs: [ { text: "plain " }, { text: "shiny", gradient: grad } ] } ] },
                { type: "table", name: "Tb", frame: { x: 1, y: 4, w: 4, h: 1 },
                    data: { rows: [ [ "a", { text: [ { text: "b", gradient: grad } ] } ] ] } } ] } ])
        const doc = await slideDoc(deck, 0)
        const gradRuns = elements(doc, "a:rPr").filter((rPr) => childrenOf(rPr, [ "a:gradFill" ]).length > 0)
        expect(gradRuns).toHaveLength(3)
        /*  a run's gradient replaces the paragraph's colour, the other run keeps it  */
        expect(gradRuns.every((rPr) => childrenOf(rPr, [ "a:solidFill" ]).length === 0)).toBe(true)
        const t = await read("T")
        expect(t.paragraphs?.[0]?.runs.map((r) => [ r.color, r.gradient?.angle ])).toEqual([ [ "9BBB59", undefined ], [ undefined, 0 ] ])
        expect(await failure(deck, [ { op: "el.add", slide: "0", elements: [ { type: "textbox", frame: { x: 1, y: 1, w: 1, h: 1 },
            text: [ { text: "x", color: "accent1", gradient: grad } ] } ] } ])).toBe("E_SCHEMA")
    })

    it("takes a per-stop transparency on a slide background", async () => {
        await apply(deck, [ { op: "slide.fill", slide: "0", background: { gradient: { stops: [ { color: "dk2" },
            { color: "dk2", transparency: 30 } ] } } } ])
        const doc = await slideDoc(deck, 0)
        expect(attrs(firstElement(doc, "p:bg") as Element, "a:alpha", "val")).toEqual([ "70000" ])
        expect((await stateOf(deck)).slides[0]?.background).toEqual({ gradient: { stops: [ { color: "1F497D", pos: 0 },
            { color: "1F497D", pos: 100, transparency: 30 } ] } })
    })

    it("rejects a transparency beside a gradient fill", async () => {
        expect(await failure(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", frame: { x: 1, y: 1, w: 1, h: 1 },
            fill: { gradient: { stops: [ { color: "accent1" }, { color: "accent2" } ] } }, transparency: 20 } ] } ])).toBe("E_SCHEMA")
    })
})

describe("design styles", () => {
    it("card: theme gradient, soft shadow, a radius on a rounded shape only, text by contrast", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "roundRect", name: "Card", frame: { x: 1, y: 1, w: 2, h: 1.5 }, text: "Card", style: "card" },
            { type: "shape", shape: "rect", name: "Box", frame: { x: 4, y: 1, w: 2, h: 1.5 }, style: "card" } ] } ])
        const card = (await shapeOf(deck, "Card")).shape
        expect(stopsOf(spPrChild(card, "a:gradFill"))).toEqual([ "0:accent1:-", "100000:accent2:-" ])
        expect(firstElement(card, "a:outerShdw")).not.toBeNull()
        expect(attrs(card, "a:gd", "fmla")).toEqual([ "val 5333" ])
        expect(firstElement(firstElement(card, "a:rPr") as Element, "a:schemeClr")?.getAttribute("val")).toBe("lt1")
        expect(attrs((await shapeOf(deck, "Box")).shape, "a:gd", "fmla")).toEqual([])
        /*  no colour of pptc's own: every colour is a theme slot  */
        expect(elements(card, "a:srgbClr")).toEqual([])
    })

    it("pill, glass and heading-rule; the fields given beside a style win", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "roundRect", name: "Pill", frame: { x: 1, y: 1, w: 3, h: 0.3 }, style: "pill", fill: "accent4" },
            { type: "textbox", name: "Glass", frame: { x: 1, y: 2, w: 3, h: 1 }, text: "g", style: "glass" },
            { type: "shape", shape: "line", name: "Rule", frame: { x: 1, y: 4, w: 6 }, style: "heading-rule", borderPt: 4 },
            { type: "connector", name: "Link", from: [ 1, 5 ], to: [ 6, 5 ], style: "heading-rule" } ] } ])
        const pill = (await shapeOf(deck, "Pill")).shape
        expect(attrs(pill, "a:gd", "fmla")).toEqual([ "val 50000" ])
        expect(firstElement(spPrChild(pill, "a:solidFill") as Element, "a:schemeClr")?.getAttribute("val")).toBe("accent4")
        const glass = (await shapeOf(deck, "Glass")).shape
        expect(stopsOf(spPrChild(glass, "a:gradFill"))).toEqual([ "0:tx1:20000", "100000:tx1:5000" ])
        expect(spPrChild(glass, "a:ln")?.getAttribute("w")).toBe("9525")
        expect(firstElement(firstElement(glass, "a:rPr") as Element, "a:schemeClr")?.getAttribute("val")).toBe("dk1")
        const rule = (await shapeOf(deck, "Rule")).shape
        expect(spPrChild(rule, "a:ln")?.getAttribute("w")).toBe("50800")
        expect(stopsOf(childrenOf(spPrChild(rule, "a:ln"), [ "a:gradFill" ])[0] ?? null)).toEqual([ "0:accent1:-", "100000:accent2:-" ])
        expect(spPrChild((await shapeOf(deck, "Link")).shape, "a:ln")?.getAttribute("w")).toBe("25400")
    })

    it("rejects a style that does not fit the element", async () => {
        const fails = async (element: Record<string, unknown>): Promise<string | null> =>
            await failure(deck, [ { op: "el.add", slide: "0", elements: [ { frame: { x: 1, y: 1, w: 1, h: 1 }, ...element } ] } ])
        expect(await fails({ type: "shape", shape: "rect", style: "pill" })).toBe("E_SCHEMA")
        expect(await fails({ type: "shape", shape: "rect", style: "heading-rule" })).toBe("E_SCHEMA")
        expect(await fails({ type: "shape", shape: "line", style: "card" })).toBe("E_SCHEMA")
        expect(await fails({ type: "textbox", text: "x", style: "pill" })).toBe("E_SCHEMA")
    })

    it("gives new shapes the deck's default style -- not lines, textboxes or `plain` ones", async () => {
        await apply(deck, [ { op: "meta.props", set: { custom: { pptcDesignStyle: "card" } } },
            { op: "el.add", slide: "0", elements: [
                { type: "shape", shape: "roundRect", name: "D", frame: { x: 1, y: 1, w: 2, h: 1 } },
                { type: "shape", shape: "roundRect", name: "P", frame: { x: 4, y: 1, w: 2, h: 1 }, style: "plain" },
                { type: "shape", shape: "line", name: "L", frame: { x: 1, y: 3, w: 2 } },
                { type: "textbox", name: "T", frame: { x: 4, y: 3, w: 2, h: 1 }, text: "t" } ] } ])
        expect(spPrChild((await shapeOf(deck, "D")).shape, "a:gradFill")).not.toBeNull()
        for (const name of [ "P", "L", "T" ])
            expect(spPrChild((await shapeOf(deck, name)).shape, "a:gradFill")).toBeNull()
        /*  a later apply reads the default from the deck  */
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "E", frame: { x: 7, y: 1, w: 2, h: 1 } } ] } ])
        expect(firstElement((await shapeOf(deck, "E")).shape, "a:outerShdw")).not.toBeNull()
        await apply(deck, [ { op: "meta.props", set: { custom: { pptcDesignStyle: "neon" } } } ])
        expect(await failure(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", frame: { x: 1, y: 5, w: 1, h: 1 } } ] } ]))
            .toBe("E_SCHEMA")
    })
})

describe("el.set design fields", () => {
    it("restyles an existing shape: a style's fields, the given ones winning; none removes a shadow", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "roundRect", name: "A", frame: { x: 1, y: 1, w: 2, h: 1 }, fill: "accent3", shadow: "soft" } ] } ])
        const name = (await read("A")).name
        await apply(deck, [ { op: "el.set", slide: "0", name, style: "card", glow: { color: "accent2" } } ])
        let a = (await shapeOf(deck, "A")).shape
        expect(stopsOf(spPrChild(a, "a:gradFill"))).toEqual([ "0:accent1:-", "100000:accent2:-" ])
        expect(attrs(a, "a:gd", "fmla")).toEqual([ "val 8000" ])
        expect(childrenOf(firstElement(a, "a:effectLst"), undefined).map((e) => e.nodeName)).toEqual([ "a:glow", "a:outerShdw" ])
        await apply(deck, [ { op: "el.set", slide: "0", name, shadow: "none", glow: "none", fill: "accent5", radius: "full" } ])
        a = (await shapeOf(deck, "A")).shape
        expect(childrenOf(firstElement(a, "a:effectLst"), undefined)).toEqual([])
        expect(spPrChild(a, "a:gradFill")).toBeNull()
        expect(attrs(a, "a:gd", "fmla")).toEqual([ "val 50000" ])
        /*  a restyle replaces the shadow: only a card casts one  */
        await apply(deck, [ { op: "el.set", slide: "0", name, style: "card" } ])
        expect(firstElement((await shapeOf(deck, "A")).shape, "a:outerShdw")).not.toBeNull()
        await apply(deck, [ { op: "el.set", slide: "0", name, style: "glass" } ])
        expect(firstElement((await shapeOf(deck, "A")).shape, "a:outerShdw")).toBeNull()
        expect(await verifyFile(deck)).toEqual([])
    })

    it("sets a gradient fill and outline on an existing element and checks the element's type", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "rect", name: "R", frame: { x: 1, y: 1, w: 2, h: 1 }, fill: "accent1", transparency: 40 } ] } ])
        const name = (await read("R")).name
        const grad = { gradient: { stops: [ { color: "accent1" }, { color: "accent2" } ] } }
        await apply(deck, [ { op: "el.set", slide: "0", name, fill: grad, border: grad } ])
        expect((await read("R")).fill).toEqual({ gradient: { stops: [ { color: "4F81BD", pos: 0 }, { color: "C0504D", pos: 100 } ] } })
        expect(typeof (await read("R")).border).toBe("object")
        expect(await failure(deck, [ { op: "el.set", slide: "0", name, transparency: 10 } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.set", slide: "0", name, radius: 0.1 } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.set", slide: "0", name, style: "pill" } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.set", slide: "0", name, style: "Medium Style 2 - Accent 1" } ])).toBe("E_SCHEMA")
    })

    it("restyles an element planned earlier in the document, and a Morph state", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "roundRect", name: "!!Box", frame: { x: 1, y: 1, w: 2, h: 1 }, fill: "accent3" } ] },
        { op: "el.set", slide: "0", name: "!!Box", style: "pill" },
        { op: "slide.morph", from: "0", changes: [ { op: "el.set", name: "!!Box", style: "card", frame: { x: 5 } } ] } ])
        const first = (await stateOf(deck)).slides[0]?.shapes.find((sh) => sh.name === "!!Box")
        expect(first?.radius).toBe("full")
        const morph = (await stateOf(deck)).slides[1]?.shapes.find((sh) => sh.name === "!!Box")
        expect(morph?.shadow?.blurPt).toBe(6)
        expect(morph?.frame?.x).toBe(5)
    })
})
