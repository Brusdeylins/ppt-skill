/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Unit: the step list of a slide (core/ops/registry `SlideStep`) on a
**  synthetic deck -- steps filed in op order but where the ops' contract
**  files them ahead (layout changes and text.replace first, a fill ahead
**  of the edits of its placeholder, a footer-band step and a removal ahead
**  of the stacking steps), the band tag of steps after a footer-band step,
**  and the deep copy of slide.copy.
*/

import { describe, expect, it } from "vitest"
import { planOps } from "../../src/core/ops/planner.js"
import type { DeckState, Frame, Layout, Placeholder, ShapeInfo } from "../../src/core/model.js"
import type { OpsDocument } from "../../src/schema/ops.js"

const F = (x: number, y: number, w: number, h: number): Frame => ({ x, y, w, h })

/**  a layout placeholder  */
const ph = (idx: number, kind: Placeholder["kind"], frame: Frame | null): Placeholder =>
    ({ idx, kind, name: `${kind} ${idx}`, frame, capacity: null })

const LAYOUTS: Layout[] = [
    { index: 0, name: "CONTENT", placeholders: [ ph(0, "title", F(0.5, 0.3, 9, 1.2)), ph(1, "body", F(0.5, 1.6, 9, 4.9)) ],
        reserved: [ F(3.5, 6.9, 3, 0.4) ] }
]

/**  a shape of the slide  */
const shape = (name: string, extra: Partial<ShapeInfo>): ShapeInfo =>
    ({ name, id: 0, type: "textbox", placeholderIdx: null, placeholderKind: null, frame: F(1, 5, 2, 0.5), text: "t", ...extra })

const DECK: DeckState = {
    file: "deck.pptx", rev: "r", slideSize: { w: 10, h: 7.5 }, sections: [], customProps: {},
    layoutSlots: [ [ { type: "title", idx: 0 }, { type: "obj", idx: 1 }, { type: "ftr", idx: 11 } ] ],
    layoutBands: [ [ { type: "ftr", name: "Footer 3", frame: F(3.5, 6.9, 3, 0.4) } ] ],
    slides: [ { id: 256, index: 0, title: "T", layoutName: "CONTENT", layoutIndex: 0, notes: null, hidden: false,
        part: "ppt/slides/slide1.xml", section: null, shapes: [
            shape("Title 1", { type: "placeholder", placeholderIdx: 0, placeholderKind: "title", frame: null }),
            shape("Body 2", { type: "placeholder", placeholderIdx: 1, placeholderKind: "body", frame: null }),
            shape("Footer 4", { type: "placeholder", placeholderIdx: 11, placeholderKind: "footer", frame: null }),
            shape("Box", {}),
            shape("Old", {}) ] } ]
}

/**  plan a document on the deck  */
const plan = (ops: unknown[]): ReturnType<typeof planOps> =>
    planOps({ ops } as OpsDocument, DECK, LAYOUTS, null, 8, null)

describe("slide step list", () => {
    it("files steps in op order, the contract's exceptions ahead", () => {
        const entry = plan([
            { op: "el.add", slide: "0", elements: [ { type: "textbox", name: "X", frame: { x: 1, y: 2, w: 2, h: 1 }, text: "x" } ] },
            { op: "el.set", slide: "0", name: "Body 2", fontColor: "FF0000" },
            { op: "el.set", slide: "0", name: "Footer 4", altText: "Fuss", text: "alt" },
            { op: "slide.fill", slide: "0", footer: "Neu", placeholders: { body: { text: "Inhalt" } } },
            { op: "text.replace", find: "t", replace: "u" },
            { op: "el.rm", slide: "0", name: "Old" },
            { op: "el.set", slide: "0", name: "Footer 4", zOrder: "back" }
        ]).entries[0]
        expect(entry?.steps.map((s) => s.kind === "edit" ? `edit ${s.edit.name}${s.edit.band ?? ""}`
            : s.kind === "fill" ? `fill ${s.fill.phName}` : s.kind === "zOrder" ? `zOrder ${String(s.target)}${s.band ?? ""}`
                : s.kind === "remove" ? `remove ${s.name}` : s.kind)).toEqual([
            "replace", "band", "remove Old", "add", "fill Body 2", "edit Body 2", "edit Footer 4ftr", "zOrder Footer 4ftr"
        ])
        /*  the footer's text gives way to the footer field  */
        expect(entry?.edits.find((e) => e.name === "Footer 4")?.set).toEqual({ altText: "Fuss" })
        expect(entry?.footer).toBe("Neu")
    })

    it("keeps one band step of a type, unless a removal lies between", () => {
        const kinds = (ops: unknown[]): string[] => plan(ops).entries[0]?.steps.map((s) => s.kind === "band"
            ? `band ${String(s.content)}` : s.kind) ?? []
        expect(kinds([ { op: "slide.fill", slide: "0", footer: "a" }, { op: "slide.fill", slide: "0", footer: "b" } ]))
            .toEqual([ "band b" ])
        expect(kinds([ { op: "slide.fill", slide: "0", footer: "a" }, { op: "el.rm", slide: "0", name: "Footer 4" },
            { op: "slide.fill", slide: "0", footer: "b" } ])).toEqual([ "band a", "remove", "band b" ])
    })

    it("copies the steps of a slide with their own planned elements", () => {
        const [ source, copy ] = plan([
            { op: "el.add", slide: "0", elements: [ { type: "textbox", name: "X", frame: { x: 1, y: 2, w: 2, h: 1 }, text: "x" } ] },
            { op: "el.set", slide: "0", name: "X", zOrder: "back" },
            { op: "slide.copy", slide: "0" },
            { op: "el.set", slide: "1", name: "X", text: "y" }
        ]).entries
        const element = (entry: typeof source): unknown => entry?.stepsOf("zOrder")[0]?.target
        expect(copy?.elements[0]).toBe(element(copy))
        expect(source?.elements[0]).toBe(element(source))
        expect(source?.elements[0]?.spec).toMatchObject({ text: "x" })
        expect(copy?.elements[0]?.spec).toMatchObject({ text: "y" })
    })
})
