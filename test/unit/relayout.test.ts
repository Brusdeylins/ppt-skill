/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Unit: the planning of a layout change (core/ops/relayout) on a
**  synthetic deck -- which placeholder takes which, which stays, which
**  goes, fresh idx and names, and the read model later ops see.
*/

import { describe, expect, it } from "vitest"
import { planOps } from "../../src/core/ops/planner.js"
import type { DeckState, Frame, Layout, Placeholder, PlaceholderSlot, ShapeInfo, SlideSlot } from "../../src/core/model.js"
import type { OpsDocument } from "../../src/schema/ops.js"

const F = (x: number, y: number, w: number, h: number): Frame => ({ x, y, w, h })

/**  a layout placeholder  */
const ph = (idx: number, kind: Placeholder["kind"], frame: Frame | null): Placeholder =>
    ({ idx, kind, name: `${kind} ${idx}`, frame, capacity: null })

/**  the layouts: 0 title slide, 1 content, 2 picture with caption, 3 title only  */
const LAYOUTS: Layout[] = [
    { index: 0, name: "TITLE", placeholders: [ ph(0, "title", F(1, 2, 8, 1.5)), ph(1, "subtitle", F(1.5, 4, 7, 1.5)) ], reserved: [] },
    { index: 1, name: "CONTENT", placeholders: [ ph(0, "title", F(0.5, 0.3, 9, 1.2)), ph(1, "body", F(0.5, 1.6, 9, 4.9)) ], reserved: [] },
    { index: 2, name: "PICTURE", placeholders: [ ph(0, "title", F(2, 5.2, 6, 0.6)), ph(1, "picture", F(2, 0.7, 6, 4.5)),
        ph(2, "body", F(2, 5.8, 6, 0.9)) ], reserved: [] },
    { index: 3, name: "ONLY", placeholders: [ ph(0, "title", F(0.5, 0.3, 9, 1.2)) ], reserved: [] }
]

/**  the OOXML types of the layouts' placeholders, footer band included  */
const SLOTS: PlaceholderSlot[][] = [
    [ { type: "ctrTitle", idx: 0 }, { type: "subTitle", idx: 1 }, { type: "sldNum", idx: 12 } ],
    [ { type: "title", idx: 0 }, { type: "obj", idx: 1 }, { type: "sldNum", idx: 12 } ],
    [ { type: "title", idx: 0 }, { type: "pic", idx: 1 }, { type: "body", idx: 2 }, { type: "sldNum", idx: 12 } ],
    [ { type: "title", idx: 0 }, { type: "sldNum", idx: 13 } ]
]

/**  a placeholder shape on the slide with its slot  */
const shape = (name: string, slot: Omit<SlideSlot, "name">, extra: Partial<ShapeInfo> = {}): [ ShapeInfo, SlideSlot ] => [
    { name, id: 0, type: slot.content === "picture" ? "picture" : "placeholder", placeholderIdx: slot.idx,
        placeholderKind: slot.type === "pic" ? "picture" : slot.type === "sldNum" ? "slideNumber" : slot.type.toLowerCase().endsWith("title")
            ? (slot.type === "subTitle" ? "subtitle" : "title") : "body",
        frame: null, text: slot.content === "text" ? "text" : null, ...extra },
    { name, ...slot }
]

/**  a deck of one slide on a layout  */
const deckOf = (layoutIndex: number, shapes: [ ShapeInfo, SlideSlot ][]): DeckState => ({
    file: "deck.pptx", rev: "r", slideSize: { w: 10, h: 7.5 }, sections: [], customProps: {}, layoutSlots: SLOTS,
    slides: [ { id: 256, index: 0, title: "T", layoutName: LAYOUTS[layoutIndex]?.name ?? "", layoutIndex, shapes: shapes.map((s) => s[0]),
        notes: null, hidden: false, part: "ppt/slides/slide1.xml", section: null, slots: shapes.map((s) => s[1]) } ]
})

/**  plan a document on the deck  */
const plan = (deck: DeckState, ops: unknown[]): ReturnType<typeof planOps> =>
    planOps({ ops } as OpsDocument, deck, LAYOUTS, null, 8, null)

describe("layout change planning", () => {
    it("title slide -> content: centered title to title, subtitle to the content placeholder", () => {
        const deck = deckOf(0, [ shape("T", { type: "ctrTitle", idx: 0, content: "text" }), shape("S", { type: "subTitle", idx: 1, content: "text" }),
            shape("N", { type: "sldNum", idx: 12, content: "text" }) ])
        const entry = plan(deck, [ { op: "slide.fill", slide: "0", layout: "CONTENT" } ]).entries[0]
        expect(entry?.layoutIndex).toBe(1)
        expect(entry?.relayout?.steps[0]?.actions.map((a) => [ a.name, a.action, a.type, a.idx ])).toEqual([
            [ "T", "retarget", "title", 0 ], [ "S", "retarget", "obj", 1 ], [ "N", "retarget", "sldNum", 12 ] ])
    })

    it("content -> picture: text goes into the caption, not the picture placeholder; pptc names follow the idx", () => {
        const deck = deckOf(1, [ shape("PptcPh-0", { type: "title", idx: 0, content: "text" }),
            shape("PptcPh-1", { type: "obj", idx: 1, content: "text" }) ])
        const p = plan(deck, [ { op: "slide.fill", slide: "0", layout: "PICTURE", placeholders: { image: { image: "x.png" } } },
            { op: "el.set", slide: "0", name: "PptcPh-2", altText: "caption" } ])
        const entry = p.entries[0]
        expect(entry?.relayout?.steps[0]?.actions.map((a) => [ a.action, a.type, a.idx, a.rename ?? "-" ])).toEqual([
            [ "retarget", "title", 0, "-" ], [ "retarget", "body", 2, "PptcPh-2" ] ])
        /*  the op's image fill creates the picture placeholder  */
        expect(entry?.relayout?.steps[0]?.create).toEqual([ { idx: 1, name: "PptcPh-1" } ])
        expect(entry?.fills).toMatchObject([ { phIdx: 1, phName: "PptcPh-1", frame: F(2, 0.7, 6, 4.5) } ])
        expect(entry?.edits).toMatchObject([ { name: "PptcPh-2" } ])
    })

    it("picture -> content: the picture takes the content placeholder, an empty caption goes", () => {
        const deck = deckOf(2, [ shape("Pic", { type: "pic", idx: 1, content: "picture" }, { frame: F(2, 0.7, 6, 4.5) }),
            shape("Cap", { type: "body", idx: 2, content: null }) ])
        const actions = plan(deck, [ { op: "slide.fill", slide: "0", layout: 1 } ]).entries[0]?.relayout?.steps[0]?.actions
        /*  its frame is the old layout's: it takes the new one  */
        expect(actions).toEqual([
            { name: "Pic", action: "retarget", type: "obj", idx: 1, frame: F(0.5, 1.6, 9, 4.9) },
            { name: "Cap", action: "remove", type: "body", idx: 2, frame: null } ])
    })

    it("a frame of its own stays; unmatched content stays with the old frame, a fresh idx when the layout uses its own", () => {
        const deck = deckOf(2, [ shape("T", { type: "title", idx: 0, content: "text" }, { frame: F(1, 1, 3, 1) }),
            shape("Pic", { type: "pic", idx: 1, content: "picture" }, { frame: F(2, 0.7, 6, 4.5) }),
            shape("Cap", { type: "body", idx: 2, content: "text" }), shape("N", { type: "sldNum", idx: 12, content: "text" }) ])
        const p = plan(deck, [ { op: "slide.fill", slide: "0", layout: "ONLY" } ])
        const actions = p.entries[0]?.relayout?.steps[0]?.actions
        expect(actions).toEqual([
            { name: "T", action: "retarget", type: "title", idx: 0, frame: null },
            { name: "Pic", action: "orphan", type: "pic", idx: 1, frame: null },
            { name: "Cap", action: "orphan", type: "body", idx: 2, frame: F(2, 5.8, 6, 0.9) },
            { name: "N", action: "retarget", type: "sldNum", idx: 13, frame: null } ])
        expect(p.warnings.map((w) => w.code)).toContain("W_ELEMENT_OVERLAP")
    })

    it("an orphan whose idx the new layout uses takes a fresh one", () => {
        const deck = deckOf(2, [ shape("PptcPh-1", { type: "pic", idx: 1, content: "picture" }, { frame: F(2, 0.7, 6, 4.5) }) ])
        const step = plan(deck, [ { op: "slide.fill", slide: "0", layout: "TITLE" } ]).entries[0]?.relayout?.steps[0]
        expect(step?.actions).toMatchObject([ { action: "orphan", idx: 13, rename: "PptcPh-13" } ])
    })

    it("the same layout is no change; a slide of the document fails; an unknown layout fails", () => {
        const deck = deckOf(1, [ shape("T", { type: "title", idx: 0, content: "text" }) ])
        expect(plan(deck, [ { op: "slide.fill", slide: "0", layout: "CONTENT" } ]).entries[0]?.relayout).toBeNull()
        expect(() => plan(deck, [ { op: "slide.add", layout: 1, ref: "n" }, { op: "slide.fill", slide: "$n", layout: 3 } ]))
            .toThrow(expect.objectContaining({ code: "E_SCHEMA" }))
        expect(() => plan(deck, [ { op: "slide.fill", slide: "0", layout: "NOPE" } ]))
            .toThrow(expect.objectContaining({ code: "E_ADDR_NOTFOUND" }))
    })
})
