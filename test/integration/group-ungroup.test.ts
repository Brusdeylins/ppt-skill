/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: el.group and el.ungroup -- existing and planned elements
**  grouped where the frontmost one lay (child space = box, no element
**  moves), a group's children grouped one level down, ungrouped groups
**  baked into their children (offset, scale, flips, rotation: the frames
**  `state` reads stay), ids and so glue and animations kept; the
**  regrouped elements locked for later ops of the document; plan-time
**  errors; the content guard's regroup check.
*/

import { beforeEach, describe, expect, it } from "vitest"
import type { Element } from "@xmldom/xmldom"
import type { ShapeInfo } from "../../src/core/model.js"
import { childrenOf, elements, firstElement } from "../../src/engine/xml.js"
import { shapeChildren } from "../../src/engine/xfrm.js"
import { readFileSync } from "node:fs"
import JSZip from "jszip"
import { verifyContent, type SlideExpect } from "../../src/engine/guard.js"
import { apply, craftSlide, failure, freshDeck, slideDoc, stateOf } from "../util/elements.js"
import { craftDiagram, grp, sp } from "../util/crafted.js"

let deck: string

beforeEach(async () => {
    deck = await freshDeck("group-ungroup.pptx")
    await apply(deck, [ { op: "slide.add", layout: "DEFAULT", ref: "s" } ])
    await craftDiagram(deck, 0)
})

/**  the slide's shapes, the groups' children after each group  */
const flat = (shapes: ShapeInfo[]): ShapeInfo[] => shapes.flatMap((s) => [ s, ...flat(s.children ?? []) ])

/**  every element of slide 0 by its name (generated suffix cut): its
     frame on the slide and rotation  */
const frames = async (): Promise<Record<string, unknown>> =>
    Object.fromEntries(flat((await stateOf(deck)).slides[0]?.shapes ?? []).map((s) => [ s.name.replace(/-[0-9a-f-]{36}$/, ""),
        { ...s.frame, rot: s.rotation ?? 0 } ]))

/**  the top-level names of slide 0 in stacking order  */
const top = async (index = 0): Promise<string[]> => ((await stateOf(deck)).slides[index]?.shapes ?? []).filter((s) => s.type !== "placeholder")
    .map((s) => s.name.replace(/-[0-9a-f-]{36}$/, ""))

/**  a frame rounded to two decimals, for comparisons  */
const round = (f: Record<string, unknown>): Record<string, unknown> =>
    Object.fromEntries(Object.entries(f).map(([ k, v ]) => [ k, v === null || typeof v !== "object" ? v
        : Object.fromEntries(Object.entries(v as Record<string, number>).map(([ a, n ]) => [ a, Math.round(n * 100) / 100 ])) ]))

describe("el.group", () => {
    it("groups existing elements where the frontmost lay; nothing moves on the slide", async () => {
        const before = await frames()
        await apply(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" } ])
        expect(await top()).toEqual([ "Gruppe", "Paar", "Pfeil", "Bogen", "Frei" ])
        const after = await frames()
        expect(round(after)).toMatchObject(round({ ...before, Paar: { x: 5, y: 1, w: 3, h: 4, rot: 0 } }))
        const state = await stateOf(deck)
        const paar = state.slides[0]?.shapes.find((s) => s.name === "Paar") as ShapeInfo
        expect(paar.children?.map((c) => c.path)).toEqual([ [ "Paar", "Box" ], [ "Paar", "Kreis" ] ])
        /*  the glue stays: the connectors name the children by path  */
        const pfeil = state.slides[0]?.shapes.find((s) => s.name === "Pfeil") as ShapeInfo
        expect([ pfeil.from, pfeil.to ]).toEqual([ { el: [ "Paar", "Box" ], side: "bottom" }, { el: [ "Paar", "Kreis" ], side: "top" } ])
        /*  the child space is the box  */
        const group = firstElement((await slideDoc(deck, 0)).documentElement as Element, "p:grpSp") as Element
        const xfrm = elements((await slideDoc(deck, 0)).documentElement as Element, "p:grpSp")
            .find((g) => firstElement(g, "p:cNvPr")?.getAttribute("name") === "Paar") as Element
        expect(group).not.toBeNull()
        const attrs = (tag: string): string[] => [ "x", "y", "cx", "cy" ].flatMap((a) => firstElement(xfrm, tag)?.getAttribute(a) ?? [])
        expect(attrs("a:off")).toEqual(attrs("a:chOff"))
        expect(attrs("a:ext")).toEqual(attrs("a:chExt"))
    })

    it("groups elements of the document and existing ones, and a group's children one level down", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", name: "Neu", shape: "ellipse", frame: { x: 9, y: 4, w: 1, h: 1 }, text: "N" },
            { type: "connector", name: "Linie", from: { el: "Kreis" }, to: { el: "Neu" } } ] },
        { op: "el.group", slide: "0", els: [ "Neu", "Linie", "Kreis" ], name: "Trio" },
        { op: "el.group", slide: "0", els: [ [ "Gruppe", "Kind A" ], [ "Gruppe", "Kind B" ] ], name: "Paar" } ])
        const state = await stateOf(deck)
        const shapes = state.slides[0]?.shapes ?? []
        const trio = shapes.find((s) => s.name === "Trio") as ShapeInfo
        expect(trio.children?.map((c) => c.name.replace(/-[0-9a-f-]{36}$/, ""))).toEqual([ "Kreis", "Neu", "Linie" ])
        const gruppe = shapes.find((s) => s.name === "Gruppe") as ShapeInfo
        expect(gruppe.children?.map((c) => c.name)).toEqual([ "Paar", "Innen" ])
        expect(flat(shapes).find((s) => s.name === "Kind A")?.path).toEqual([ "Gruppe", "Paar", "Kind A" ])
        /*  the frames on the slide stay (the scaled child space included)  */
        expect(flat(shapes).find((s) => s.name === "Kind A")?.frame).toEqual({ x: 1, y: 1, w: 1, h: 1 })
        expect(flat(shapes).find((s) => s.name === "Kind B")?.frame).toEqual({ x: 3, y: 1, w: 1, h: 1 })
    })

    it("keeps the animations of the grouped elements", async () => {
        await apply(deck, [ { op: "anim.add", slide: "0", target: "Box", type: "entrance", effect: "fade" } ])
        await apply(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" } ])
        expect((await stateOf(deck)).slides[0]?.animations?.main).toMatchObject([ { target: [ "Paar", "Box" ], type: "entrance", effect: "fade",
            start: "click" } ])
    })

    it("fails at plan time for what a group cannot take, and locks the regrouped elements in the document", async () => {
        await apply(deck, [ { op: "slide.add", layout: "CONTENT", ref: "c", placeholders: { title: { text: "T" } } } ])
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Nope" ], name: "G" } ])).toBe("E_ADDR_NOTFOUND")
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", [ "Gruppe", "Kind A" ] ], name: "G" } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Box" ], name: "G" } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Frei" } ])).toBe("E_ADDR_AMBIGUOUS")
        const title = (await stateOf(deck)).slides[1]?.shapes[0]?.name as string
        expect(await failure(deck, [ { op: "el.add", slide: "1", elements: [ { type: "textbox", name: "T", frame: { x: 1, y: 5, w: 2, h: 1 },
            text: "x" } ] }, { op: "el.group", slide: "1", els: [ title, "T" ], name: "G" } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box" ], name: "G" } ])).toBe("E_SCHEMA")
        /*  later ops of the document cannot address what a group took  */
        for (const later of [ { op: "el.set", slide: "0", name: "Box", text: "x" }, { op: "el.set", slide: "0", name: [ "Paar", "Box" ], text: "x" },
            { op: "el.set", slide: "0", name: "Paar", frame: { x: 1 } }, { op: "el.rm", slide: "0", name: "Kreis" },
            { op: "anim.add", slide: "0", target: "Paar", type: "entrance", effect: "fade" } ])
            expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" }, later ])).toBe("E_SCHEMA")
        /*  other elements stay addressable  */
        await apply(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" }, { op: "el.set", slide: "0", name: "Frei",
            frame: { y: 6 } } ])
    })
})

describe("el.ungroup", () => {
    it("bakes a scaled group into its children: their frames stay", async () => {
        const before = await frames()
        await apply(deck, [ { op: "el.ungroup", slide: "0", el: "Gruppe" } ])
        expect(await top()).toEqual([ "Kind A", "Kind B", "Innen", "Box", "Kreis", "Pfeil", "Bogen", "Frei" ])
        const after = await frames()
        for (const name of [ "Kind A", "Kind B", "Innen", "Kind C" ])
            expect(round({ f: after[name] })).toEqual(round({ f: before[name] }))
        /*  the glue to Kind B stays  */
        const bogen = (await stateOf(deck)).slides[0]?.shapes.find((s) => s.name === "Bogen")
        expect(bogen?.from).toEqual({ el: "Kind B", side: "right" })
    })

    it("bakes rotated and mirrored groups, nested ones included", async () => {
        await craftSlide(deck, 0, (xml) => xml.replace("</p:spTree>", grp(950, "Dreh", [ 2, 3, 4, 2 ], [ 0, 0, 2, 1 ],
            sp(951, "Eins", "rect", 0, 0, 1, 0.5) + sp(952, "Zwei", "triangle", 1, 0.5, 1, 0.5)
            + grp(953, "Tief", [ 0, 0.5, 1, 0.5 ], [ 0, 0, 2, 1 ], sp(954, "Drei", "rect", 0, 0, 1, 1)))
            .replace("<a:xfrm>", "<a:xfrm rot=\"1800000\" flipH=\"1\">").replace(/(name="Zwei"[^]*?)<a:xfrm>/, "$1<a:xfrm rot=\"1200000\">")
            + "</p:spTree>"))
        const before = await frames()
        await apply(deck, [ { op: "el.ungroup", slide: "0", el: "Dreh" } ])
        const after = await frames()
        for (const name of [ "Eins", "Zwei", "Tief", "Drei" ])
            expect(round({ f: after[name] })).toEqual(round({ f: before[name] }))
        const zwei = elements((await slideDoc(deck, 0)).documentElement as Element, "p:sp")
            .find((s) => firstElement(s, "p:cNvPr")?.getAttribute("name") === "Zwei") as Element
        expect(firstElement(zwei, "a:xfrm")?.getAttribute("flipH")).toBe("1")
        /*  turned 20 degrees in a group mirrored and turned by 30: 10 on the slide  */
        expect(firstElement(zwei, "a:xfrm")?.getAttribute("rot")).toBe("600000")
        expect(before["Zwei"]).toMatchObject({ rot: 10 })
    })

    it("ungroups a nested group into its group, and a group the document's earlier op set", async () => {
        await apply(deck, [ { op: "el.set", slide: "0", name: [ "Gruppe", "Innen", "Kind C" ], text: "C neu" },
            { op: "el.ungroup", slide: "0", el: [ "Gruppe", "Innen" ] } ])
        const gruppe = (await stateOf(deck)).slides[0]?.shapes.find((s) => s.name === "Gruppe") as ShapeInfo
        expect(gruppe.children?.map((c) => [ c.name, c.text ])).toEqual([ [ "Kind A", "Kind A" ], [ "Kind B", "Kind B" ], [ "Kind C", "C neu" ] ])
        expect(gruppe.children?.[2]?.frame).toEqual({ x: 1, y: 2.25, w: 1, h: 0.25 })
        const doc = await slideDoc(deck, 0)
        expect(elements(doc.documentElement as Element, "p:grpSp").map((g) => firstElement(g, "p:cNvPr")?.getAttribute("name")))
            .toEqual([ "Gruppe" ])
        expect(shapeChildren(elements(doc.documentElement as Element, "p:grpSp")[0] as Element)).toHaveLength(3)
        expect(childrenOf(elements(doc.documentElement as Element, "p:grpSp")[0] as Element, [ "p:grpSp" ])).toHaveLength(0)
    })

    it("fails at plan time on no group and on an animated group", async () => {
        expect(await failure(deck, [ { op: "el.ungroup", slide: "0", el: "Box" } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.ungroup", slide: "0", el: "Nope" } ])).toBe("E_ADDR_NOTFOUND")
        await apply(deck, [ { op: "anim.add", slide: "0", target: "Gruppe", type: "entrance", effect: "fade" } ])
        expect(await failure(deck, [ { op: "el.ungroup", slide: "0", el: "Gruppe" } ])).toBe("E_SCHEMA")
        /*  cleared first: it ungroups  */
        await apply(deck, [ { op: "anim.clear", slide: "0", target: "Gruppe" }, { op: "el.ungroup", slide: "0", el: "Gruppe" } ])
        expect(await top()).toContain("Kind A")
        /*  the children leave the group's path in the document  */
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" },
            { op: "el.ungroup", slide: "0", el: "Paar" } ])).toBe("E_SCHEMA")
    })

    it("copies a slide with its group steps", async () => {
        await apply(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" }, { op: "slide.copy", slide: "0" } ])
        for (const index of [ 0, 1 ])
            expect(await top(index)).toEqual([ "Gruppe", "Paar", "Pfeil", "Bogen", "Frei" ])
    })
})

describe("regroup guard", () => {
    it("blocks a group whose members do not lie in it, and an ungroup that loses an element", async () => {
        const before = await JSZip.loadAsync(readFileSync(deck))
        const part = (await stateOf(deck)).slides[0]?.part as string
        await apply(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" } ])
        const after = await JSZip.loadAsync(readFileSync(deck))
        const expect0: SlideExpect = { source: part, label: "D", notes: false, assets: "any" }
        expect((await verifyContent(before, after, [ { ...expect0, regroups: [ { kind: "group", name: "Paar", ids: [ 910, 911 ] } ] } ]))
            .blocked).toEqual([])
        expect((await verifyContent(before, after, [ { ...expect0, regroups: [ { kind: "group", name: "Paar", ids: [ 910, 901 ] } ] } ]))
            .blocked.some((f) => f.includes("would not lie in that group"))).toBe(true)
        expect((await verifyContent(before, after, [ { ...expect0, regroups: [ { kind: "ungroup", id: 900, ids: [ 901, 999 ] } ] } ]))
            .blocked.some((f) => f.includes("missing"))).toBe(true)
        expect((await verifyContent(before, after, [ { ...expect0, regroups: [ { kind: "ungroup", id: 900, ids: [ 901 ] } ] } ]))
            .blocked.some((f) => f.includes("still be there"))).toBe(true)
    })
})
