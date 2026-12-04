/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: el.group and el.ungroup -- existing and planned elements
**  grouped where the frontmost one lay (child space = box, no element
**  moves), a group's children grouped one level down, ungrouped groups
**  baked into their children (offset, scale, flips, rotation: the frames
**  `state` reads stay), ids and so glue and animations kept; later ops
**  of the same document address the regrouped elements as `state` lists
**  them after the apply (el.set, el.rm, anim, connectors, a layout
**  change, slide.morph changes; a formed group removed as its members,
**  ungrouped again, renamed); the overlap lint on groups (by their
**  elements with text, as the regroups leave them); plan-time errors;
**  the content guard's regroup check, also where later ops changed a
**  regroup.
*/

import { beforeEach, describe, expect, it } from "vitest"
import type { Element } from "@xmldom/xmldom"
import type { ShapeInfo } from "../../src/core/model.js"
import { childrenOf, elements, firstElement } from "../../src/engine/xml.js"
import { shapeChildren } from "../../src/engine/xfrm.js"
import { readFileSync } from "node:fs"
import JSZip from "jszip"
import { verifyContent, type SlideExpect } from "../../src/engine/guard.js"
import { DeckArchive, readDeckState, readTemplateInfo } from "../../src/engine/reader.js"
import { planOps } from "../../src/core/ops/planner.js"
import { executeOps } from "../../src/commands/apply.js"
import { OPTS, apply, craftSlide, failure, freshDeck, slideDoc, stateOf } from "../util/elements.js"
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

    it("fails at plan time for what a group cannot take", async () => {
        await apply(deck, [ { op: "slide.add", layout: "CONTENT", ref: "c", placeholders: { title: { text: "T" } } } ])
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Nope" ], name: "G" } ])).toBe("E_ADDR_NOTFOUND")
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", [ "Gruppe", "Kind A" ] ], name: "G" } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Box" ], name: "G" } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Frei" } ])).toBe("E_ADDR_AMBIGUOUS")
        const title = (await stateOf(deck)).slides[1]?.shapes[0]?.name as string
        expect(await failure(deck, [ { op: "el.add", slide: "1", elements: [ { type: "textbox", name: "T", frame: { x: 1, y: 5, w: 2, h: 1 },
            text: "x" } ] }, { op: "el.group", slide: "1", els: [ title, "T" ], name: "G" } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box" ], name: "G" } ])).toBe("E_SCHEMA")
        /*  a group's members lie in it for the later ops of the document:
            not at the top level any more  */
        for (const later of [ { op: "el.set", slide: "0", name: "Box", text: "x" }, { op: "el.rm", slide: "0", name: "Kreis" },
            { op: "anim.add", slide: "0", target: "Kreis", type: "entrance", effect: "fade" } ])
            expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" }, later ])).toBe("E_ADDR_NOTFOUND")
        /*  the last member of a group is the group: remove that  */
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" },
            { op: "el.rm", slide: "0", name: [ "Paar", "Box" ] }, { op: "el.rm", slide: "0", name: [ "Paar", "Kreis" ] } ])).toBe("E_SCHEMA")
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
        /*  an ungrouped group's children leave its path in the document  */
        expect(await failure(deck, [ { op: "el.ungroup", slide: "0", el: "Innen" },
            { op: "el.set", slide: "0", name: [ "Innen", "Kind C" ], text: "x" } ])).toBe("E_ADDR_NOTFOUND")
        /*  a group the document formed, then animated: not ungrouped  */
        expect(await failure(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" },
            { op: "anim.add", slide: "0", target: "Paar", type: "entrance", effect: "fade" }, { op: "el.ungroup", slide: "0", el: "Paar" } ]))
            .toBe("E_SCHEMA")
    })

    it("copies a slide with its group steps", async () => {
        await apply(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" }, { op: "slide.copy", slide: "0" } ])
        for (const index of [ 0, 1 ])
            expect(await top(index)).toEqual([ "Gruppe", "Paar", "Pfeil", "Bogen", "Frei" ])
    })
})

/**  the codes of an apply's warnings  */
const codes = (warnings: unknown[]): string[] => warnings.map((w) => (w as { code: string }).code)

/**  every element of slide 0 by name (suffix cut), its path and id  */
const tree = async (index = 0): Promise<Record<string, { path: string[] | undefined, id: number }>> =>
    Object.fromEntries(flat((await stateOf(deck)).slides[index]?.shapes ?? []).map((s) => [ s.name.replace(/-[0-9a-f-]{36}$/, ""),
        { path: s.path?.map((n) => n.replace(/-[0-9a-f-]{36}$/, "")), id: s.id } ]))

describe("later ops of the document address the regrouped elements", () => {
    it("edits, moves, animates and removes a group's members by their path, and the group by its name", async () => {
        const before = await frames()
        const warnings = await apply(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" },
            { op: "el.set", slide: "0", name: [ "Paar", "Box" ], text: "Box neu" },
            { op: "anim.add", slide: "0", target: [ "Paar", "Box" ], type: "entrance", effect: "fade" },
            { op: "anim.add", slide: "0", target: "Paar", type: "emphasis", effect: "teeter", start: "after" },
            { op: "el.set", slide: "0", name: "Paar", frame: { x: 9 } },
            { op: "el.rm", slide: "0", name: [ "Paar", "Kreis" ] } ])
        /*  Pfeil was glued to Kreis: unglued; Bogen glued to Box (outside
            the group) follows the move  */
        expect(codes(warnings)).toContain("W_CONNECTOR_UNGLUED")
        const state = await stateOf(deck)
        const paar = state.slides[0]?.shapes.find((s) => s.name === "Paar") as ShapeInfo
        expect(paar.children?.map((c) => [ c.name, c.text ])).toEqual([ [ "Box", "Box neu" ] ])
        const after = await frames()
        expect(round({ f: after["Paar"] })).toEqual(round({ f: { x: 9, y: 1, w: 2, h: 1, rot: 0 } }))
        expect(round({ f: after["Box"] })).toEqual(round({ f: { ...before["Box"] as object, x: 9 } }))
        expect(after["Kreis"]).toBeUndefined()
        expect(state.slides[0]?.animations?.main).toMatchObject([ { target: [ "Paar", "Box" ], type: "entrance", effect: "fade" },
            { target: "Paar", type: "emphasis", effect: "teeter", start: "after" } ])
        const bogen = state.slides[0]?.shapes.find((s) => s.name === "Bogen") as ShapeInfo
        expect(bogen.to).toEqual({ el: [ "Paar", "Box" ], side: "left" })
        expect((bogen.frame?.x ?? 0) + (bogen.frame?.w ?? 0)).toBeCloseTo(9, 1)
    })

    it("addresses an ungrouped group's children at its level: edited, removed, grouped anew, glued and explained", async () => {
        const warnings = await apply(deck, [ { op: "el.ungroup", slide: "0", el: "Gruppe" },
            { op: "el.set", slide: "0", name: "Kind A", text: "A neu" },
            { op: "el.set", slide: "0", name: [ "Innen", "Kind C" ], text: "C neu" },
            { op: "el.rm", slide: "0", name: "Kind B" },
            { op: "el.group", slide: "0", els: [ "Kind A", "Innen" ], name: "Links" },
            { op: "el.add", slide: "0", elements: [ { type: "connector", name: "Neu", from: { el: [ "Links", "Kind A" ] }, to: { el: "Box" } } ] },
            { op: "anim.explain", slide: "0", mode: "append", steps: [ { show: [ [ "Links", "Kind A" ] ] }, { highlight: { el: "Links", style: "pulse" } } ] } ])
        expect(codes(warnings)).toContain("W_CONNECTOR_UNGLUED")
        const t = await tree()
        expect(t["Gruppe"]).toBeUndefined()
        expect(t["Kind B"]).toBeUndefined()
        expect([ t["Kind A"]?.path, t["Innen"]?.path, t["Kind C"]?.path ]).toEqual([ [ "Links", "Kind A" ], [ "Links", "Innen" ],
            [ "Links", "Innen", "Kind C" ] ])
        /*  ids stay  */
        expect([ t["Kind A"]?.id, t["Innen"]?.id, t["Kind C"]?.id ]).toEqual([ 901, 903, 904 ])
        const state = await stateOf(deck)
        const texts = Object.fromEntries(flat(state.slides[0]?.shapes ?? []).map((s) => [ s.name, s.text ]))
        expect([ texts["Kind A"], texts["Kind C"] ]).toEqual([ "A neu", "C neu" ])
        const neu = flat(state.slides[0]?.shapes ?? []).find((s) => s.name.startsWith("Neu")) as ShapeInfo
        expect([ neu.from?.el, neu.to?.el ]).toEqual([ [ "Links", "Kind A" ], "Box" ])
        expect(state.slides[0]?.animations?.main.map((s) => s.target)).toEqual([ [ "Links", "Kind A" ], "Links" ])
    })

    it("takes elements the document added into a group and addresses them in it", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", name: "Neu", shape: "ellipse", frame: { x: 9, y: 4, w: 1, h: 1 }, text: "N" },
            { type: "textbox", name: "Weg", frame: { x: 9, y: 5.5, w: 1, h: 0.5 }, text: "W" } ] },
        { op: "el.group", slide: "0", els: [ "Neu", "Weg", "Kreis" ], name: "Trio" },
        { op: "el.set", slide: "0", name: [ "Trio", "Neu" ], text: "N neu", fill: "accent2" },
        { op: "anim.add", slide: "0", target: [ "Trio", "Neu" ], type: "entrance", effect: "fade" },
        { op: "el.rm", slide: "0", name: [ "Trio", "Weg" ] },
        { op: "el.set", slide: "0", name: [ "Trio", "Neu" ], rename: "Mond" } ])
        const state = await stateOf(deck)
        const trio = state.slides[0]?.shapes.find((s) => s.name === "Trio") as ShapeInfo
        expect(trio.children?.map((c) => [ c.name, c.text ])).toEqual([ [ "Kreis", "Kreis" ], [ "Mond", "N neu" ] ])
        expect(state.slides[0]?.animations?.main.map((s) => s.target)).toEqual([ [ "Trio", "Mond" ] ])
        /*  a planned member's frame after its group moved: not followed  */
        expect(await failure(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", name: "Neu2", shape: "rect", frame: { x: 9, y: 6, w: 1, h: 0.5 } } ] },
        { op: "el.group", slide: "0", els: [ "Neu2", "Frei" ], name: "Zwei" }, { op: "el.set", slide: "0", name: "Zwei", frame: { y: 5 } },
        { op: "el.set", slide: "0", name: [ "Zwei", "Neu2" ], frame: { x: 8 } } ])).toBe("E_SCHEMA")
    })

    it("removes a group the document formed as its members, ungroups it again, renames it", async () => {
        const ids = await tree()
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", name: "Neu", shape: "rect", frame: { x: 9, y: 4, w: 1, h: 1 } } ] },
            { op: "el.group", slide: "0", els: [ "Box", "Neu" ], name: "Weg" }, { op: "el.set", slide: "0", name: "Weg", frame: { y: 2 } },
            { op: "el.rm", slide: "0", name: "Weg" },
            { op: "el.group", slide: "0", els: [ "Gruppe", "Kreis" ], name: "Hin" }, { op: "el.ungroup", slide: "0", el: "Hin" },
            { op: "el.group", slide: "0", els: [ "Pfeil", "Frei" ], name: "Alt" }, { op: "el.set", slide: "0", name: "Alt", rename: "Linien" },
            { op: "el.set", slide: "0", name: [ "Linien", "Frei" ], dash: "dash" } ])
        const t = await tree()
        expect(Object.keys(t).filter((n) => [ "Box", "Neu", "Weg", "Hin" ].includes(n))).toEqual([])
        expect(await top()).toEqual([ "Gruppe", "Kreis", "Bogen", "Linien" ])
        expect([ t["Gruppe"]?.id, t["Kreis"]?.id, t["Pfeil"]?.path ]).toEqual([ ids["Gruppe"]?.id, ids["Kreis"]?.id, [ "Linien", "Pfeil" ] ])
        const frei = flat((await stateOf(deck)).slides[0]?.shapes ?? []).find((s) => s.name === "Frei")
        expect(frei?.dash).toBe("dash")
    })

    it("removes an existing group with the regroups the document made in it", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", name: "Stern", shape: "rect", frame: { x: 9, y: 4, w: 1, h: 1 } } ] },
            { op: "el.group", slide: "0", els: [ [ "Gruppe", "Kind A" ], [ "Gruppe", "Kind B" ] ], name: "Zwei" },
            { op: "el.ungroup", slide: "0", el: [ "Gruppe", "Innen" ] },
            { op: "el.set", slide: "0", name: [ "Gruppe", "Zwei", "Kind A" ], text: "weg" },
            { op: "el.rm", slide: "0", name: "Gruppe" } ])
        const t = await tree()
        expect([ "Gruppe", "Zwei", "Kind A", "Innen", "Kind C" ].map((n) => t[n])).toEqual([ undefined, undefined, undefined, undefined, undefined ])
        expect(await top()).toEqual([ "Box", "Kreis", "Pfeil", "Bogen", "Frei", "Stern" ])
    })

    it("gives a group formed after an ungroup an id of its own, not the ungrouped group's", async () => {
        await apply(deck, [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" } ])
        const old = (await tree())["Paar"]?.id as number
        expect(old).toBe(923)
        await apply(deck, [ { op: "el.ungroup", slide: "0", el: "Paar" }, { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Neu" } ])
        const t = await tree()
        expect(t["Paar"]).toBeUndefined()
        expect(t["Neu"]?.id).toBeGreaterThan(old)
    })

    it("changes the layout of a regrouped slide and copies it by slide.morph with changes to the group", async () => {
        await apply(deck, [ { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "T" } } } ])
        await craftDiagram(deck, 1, 800)
        await apply(deck, [ { op: "el.group", slide: "1", els: [ "Box", "Kreis" ], name: "Paar" },
            { op: "slide.fill", slide: "1", layout: "TWO_COLUMN" },
            { op: "el.set", slide: "1", name: [ "Paar", "Kreis" ], text: "K" },
            { op: "slide.morph", from: "1", changes: [ { op: "el.set", name: "Paar", frame: { y: 3 } },
                { op: "el.set", name: [ "Paar", "Box" ], text: "B" } ] } ])
        const state = await stateOf(deck)
        expect(state.slides[1]?.layoutName).toBe("TWO_COLUMN")
        const paar = (i: number): ShapeInfo => state.slides[i]?.shapes.find((s) => s.name === "Paar") as ShapeInfo
        expect(paar(1).children?.map((c) => c.text)).toEqual([ "Box", "K" ])
        expect(paar(2).children?.map((c) => c.text)).toEqual([ "B", "K" ])
        expect(paar(2).frame?.y).toBeCloseTo(3, 2)
        expect(paar(1).frame?.y).toBeCloseTo(1, 2)
    })
})

describe("the overlap lint on groups (W_ELEMENT_OVERLAP)", () => {
    /**  the covered elements an apply's overlap warnings name  */
    const covers = (warnings: unknown[]): string[] => (warnings as { code: string, covers?: string }[])
        .filter((w) => w.code === "W_ELEMENT_OVERLAP").map((w) => w.covers ?? "")

    it("counts a group by its elements that show text, not its whole frame", async () => {
        /*  between Kind A and Kind B: inside Gruppe's frame, beside its
            elements; over Kind A: Gruppe's text is covered  */
        const add = (x: number): unknown[] => [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "X",
            frame: { x, y: 1.2, w: 0.8, h: 0.5 }, text: "x" } ] } ]
        expect(covers(await apply(deck, add(2.1)))).toEqual([])
        expect(covers(await apply(deck, add(1.1)))).toEqual([ "Gruppe" ])
    })

    it("sees the slide as the regroups of the document leave it", async () => {
        /*  an ungrouped group is gone: its children lie on their own --
            in the same document, on a copy, after a group formed and
            ungrouped again, in a later document  */
        const lower = (slide: string): unknown => ({ op: "el.set", slide, name: "Kind A", frame: { y: 1.2 } })
        const ungroup = (slide: string): unknown => ({ op: "el.ungroup", slide, el: "Gruppe" })
        const dry = async (ops: unknown[]): Promise<unknown[]> =>
            (await executeOps(deck, { ops } as never, { ...OPTS, dryRun: true })).warnings as unknown[]
        expect(covers(await dry([ ungroup("0"), lower("0") ]))).toEqual([])
        expect(covers(await dry([ { op: "slide.copy", slide: "0", ref: "c" }, ungroup("$c"), lower("$c") ]))).toEqual([])
        expect(covers(await dry([ ungroup("0"), { op: "el.group", slide: "0", els: [ "Kind A", "Kind B" ], name: "Oben" },
            { op: "el.ungroup", slide: "0", el: "Oben" }, lower("0") ]))).toEqual([])
        /*  a group the document forms does not cover its own members  */
        expect(covers(await dry([ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" },
            { op: "el.set", slide: "0", name: "Paar", frame: { x: 5.5 } } ]))).toEqual([])
        /*  what lies beside stays an obstacle  */
        expect(covers(await dry([ ungroup("0"), { op: "el.set", slide: "0", name: "Kind A", frame: { x: 2.8 } } ]))).toEqual([ "Kind B" ])
        await apply(deck, [ ungroup("0") ])
        expect(covers(await apply(deck, [ lower("0") ]))).toEqual([])
    })

    it("places a child given a frame after its group moved where the frame says, one given before with the group", async () => {
        /*  the warnings of the added element (the moved group covers Box)  */
        const dry = async (ops: unknown[]): Promise<unknown[]> =>
            ((await executeOps(deck, { ops } as never, { ...OPTS, dryRun: true })).warnings as { element?: string }[])
                .filter((w) => w.element === "X")
        const move = { op: "el.set", slide: "0", name: "Gruppe", frame: { x: 5 } }
        const place = { op: "el.set", slide: "0", name: [ "Gruppe", "Kind A" ], frame: { x: 1, y: 5.6 } }
        const add = (x: number): unknown => ({ op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "X",
            frame: { x, y: 5.7, w: 0.8, h: 0.5 }, text: "x" } ] })
        /*  after: Kind A lies at 1,5.6; before: the group takes it to 5,5.6  */
        expect(covers(await dry([ move, place, add(1.1) ]))).toEqual([ "Gruppe" ])
        expect(covers(await dry([ move, place, add(5.1) ]))).toEqual([])
        expect(covers(await dry([ place, move, add(5.1) ]))).toEqual([ "Gruppe" ])
        expect(covers(await dry([ place, move, add(1.1) ]))).toEqual([])
    })

    it("lints a child moved onto the text of an element of its group, not onto its own place", async () => {
        const set = (frame: unknown): unknown[] => [ { op: "el.set", slide: "0", name: [ "Gruppe", "Kind A" ], frame } ]
        expect(covers(await apply(deck, set({ x: 1.05 })))).toEqual([])
        expect(covers(await apply(deck, set({ x: 2.9, y: 1.1 })))).toEqual([ "Gruppe / Kind B" ])
    })
})

describe("regroup guard", () => {
    it("checks the regroups as the later ops of the document leave them", async () => {
        const archive = await DeckArchive.open(deck)
        const state = await readDeckState(archive)
        const info = await readTemplateInfo(archive)
        const ops = [ { op: "el.group", slide: "0", els: [ "Box", "Kreis", "Frei" ], name: "Paar" },
            { op: "el.rm", slide: "0", name: [ "Paar", "Kreis" ] },
            { op: "el.group", slide: "0", els: [ [ "Paar", "Frei" ], [ "Paar", "Box" ] ], name: "Innen2" },
            { op: "el.ungroup", slide: "0", el: "Gruppe" }, { op: "el.rm", slide: "0", name: "Kind B" },
            { op: "el.group", slide: "0", els: [ "Kind A", "Innen" ], name: "Links" }, { op: "el.ungroup", slide: "0", el: "Links" } ]
        const plan = planOps({ ops } as never, state, info.layouts, null, 8, null)
        const steps = plan.entries[0]?.steps ?? []
        expect(steps.flatMap((s): unknown[] => s.kind === "group" ? [ [ s.group.name, s.group.ids ] ] : s.kind === "ungroup" ? [ [ s.id, s.ids ] ] : []))
            .toEqual([ [ "Paar", [] ], [ "Innen2", [ 922, 910 ] ], [ 900, [ 901, 903, 904 ] ], [ "Links", [ 901, 903 ] ], [ 0, [ 901, 903, 904 ] ] ])
        /*  the apply passes the guard with them  */
        await apply(deck, ops)
        const t = await tree()
        expect([ t["Box"]?.path, t["Frei"]?.path, t["Kind A"]?.path, t["Kind C"]?.path ]).toEqual([ [ "Paar", "Innen2", "Box" ],
            [ "Paar", "Innen2", "Frei" ], undefined, [ "Innen", "Kind C" ] ])
    })

    it("ungroups an outer group, then its inner group at its new level -- also after a group formed of it", async () => {
        const ops = [ { op: "el.ungroup", slide: "0", el: "Gruppe" }, { op: "el.ungroup", slide: "0", el: "Innen" } ]
        expect(await failure(deck, ops)).toBeNull()
        expect(await top()).toEqual([ "Kind A", "Kind B", "Kind C", "Box", "Kreis", "Pfeil", "Bogen", "Frei" ])
        expect(Object.keys(await tree()).filter((n) => [ "Gruppe", "Innen" ].includes(n))).toEqual([])
    })

    it("ungroups an outer group, regroups its inner group and ungroups that in its new group; inner first still works", async () => {
        const archive = await DeckArchive.open(deck)
        const state = await readDeckState(archive)
        const info = await readTemplateInfo(archive)
        const ops = [ { op: "el.ungroup", slide: "0", el: "Gruppe" }, { op: "el.group", slide: "0", els: [ "Innen", "Box" ], name: "N" },
            { op: "el.ungroup", slide: "0", el: [ "N", "Innen" ] } ]
        const plan = planOps({ ops } as never, state, info.layouts, null, 8, null)
        const steps = plan.entries[0]?.steps ?? []
        expect(steps.flatMap((s): unknown[] => s.kind === "group" ? [ [ s.group.name, s.group.ids ] ] : s.kind === "ungroup" ? [ [ s.id, s.ids ] ] : []))
            .toEqual([ [ 900, [ 901, 902, 904 ] ], [ "N", [ 910, 904 ] ], [ 903, [ 904 ] ] ])
        await apply(deck, ops)
        const t = await tree()
        expect([ t["Kind A"]?.path, t["Kind C"]?.path, t["Box"]?.path, t["Innen"], t["Gruppe"] ]).toEqual([ undefined, [ "N", "Kind C" ],
            [ "N", "Box" ], undefined, undefined ])
        /*  the inner group first, then the outer one  */
        await craftDiagram(deck, 0, 800)
        await apply(deck, [ { op: "el.ungroup", slide: "0", el: [ "Gruppe", "Innen" ] }, { op: "el.ungroup", slide: "0", el: "Gruppe" } ])
        expect(Object.keys(await tree()).filter((n) => [ "Gruppe", "Innen" ].includes(n))).toEqual([])
    })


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

    it("blocks a group or an ungroup the plan does not make", async () => {
        const before = await JSZip.loadAsync(readFileSync(deck))
        const part = (await stateOf(deck)).slides[0]?.part as string
        const expect0: SlideExpect = { source: part, label: "D", notes: false, assets: "any" }
        const findings = async (ops: unknown[], expects: SlideExpect): Promise<string[]> => {
            const copy = `${deck.replace(/\.pptx$/, "")}-${Math.random().toString(36).slice(2)}.pptx`
            const { writeFileSync } = await import("node:fs")
            writeFileSync(copy, readFileSync(deck))
            await apply(copy, ops)
            return (await verifyContent(before, await JSZip.loadAsync(readFileSync(copy)), [ expects ])).blocked
        }
        /*  an output that ungroups Gruppe, or groups Box and Kreis, where
            the plan forms and dissolves no group (or another one)  */
        const ungroup = [ { op: "el.ungroup", slide: "0", el: "Gruppe" } ]
        const group = [ { op: "el.group", slide: "0", els: [ "Box", "Kreis" ], name: "Paar" } ]
        expect(await findings(ungroup, expect0)).not.toEqual([])
        expect(await findings(group, expect0)).not.toEqual([])
        expect(await findings(ungroup, { ...expect0, regroups: [ { kind: "group", name: "Paar", ids: [ 910, 911 ] } ] })).not.toEqual([])
        expect(await findings(group, { ...expect0, regroups: [ { kind: "ungroup", id: 903, ids: [ 904 ] } ] })).not.toEqual([])
        /*  as planned: none  */
        expect(await findings(ungroup, { ...expect0, regroups: [ { kind: "ungroup", id: 900, ids: [ 901, 902, 903 ] } ] })).toEqual([])
        expect(await findings(group, { ...expect0, regroups: [ { kind: "group", name: "Paar", ids: [ 910, 911 ] } ] })).toEqual([])
    })
})
