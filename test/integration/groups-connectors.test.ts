/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: group children and glued connectors (1.3 phase 1). `state`
**  lists a group's children with their paths and frames on the slide and
**  reads a connector's glue and path back; el.set and el.rm address a
**  child by its path (a frame in slide coordinates, the group fitted to
**  its children again); el.add glues connectors to elements as real
**  connectors (straight, elbow, curved); an el.set frame of an end routes
**  every connector glued to it anew -- one glued in PowerPoint too, one
**  glued to a placeholder a layout change moves -- and the result names
**  them; an el.rm of an end unglues its connectors.
*/

import { beforeEach, describe, expect, it } from "vitest"
import { readFileSync } from "node:fs"
import JSZip from "jszip"
import type { Element } from "@xmldom/xmldom"
import { connectorEnds, connectorPath, type Point } from "../../src/core/geometry.js"
import type { ShapeInfo } from "../../src/core/model.js"
import { chainOf, xfrmOf } from "../../src/engine/xfrm.js"
import { toSlide } from "../../src/core/geometry.js"
import { elements, firstElement, parseXml } from "../../src/engine/xml.js"
import { apply, applyResult, failure, freshDeck, stateOf } from "../util/elements.js"
import { craftDiagram, cxn } from "../util/crafted.js"
import { craftSlide } from "../util/elements.js"
import { executeOps } from "../../src/commands/apply.js"
import { DeckArchive, readTemplateInfo } from "../../src/engine/reader.js"
import { verifyContent, type SlideExpect } from "../../src/engine/guard.js"
import { OPTS } from "../util/elements.js"
import { verifyFile } from "../../src/engine/verify.js"

const IN = 914400

let deck: string

beforeEach(async () => {
    deck = await freshDeck("groups-connectors.pptx")
    await apply(deck, [ { op: "slide.add", layout: "DEFAULT", ref: "s" } ])
    await craftDiagram(deck, 0)
})

/**  the slide's shapes, the groups' children after each group  */
const flat = (shapes: ShapeInfo[]): ShapeInfo[] => shapes.flatMap((s) => [ s, ...flat(s.children ?? []) ])

/**  a shape of the first slide by name (children included)  */
const shape = async (name: string): Promise<ShapeInfo> => {
    const found = flat((await stateOf(deck)).slides[0]?.shapes ?? []).find((s) => s.name === name || s.name.startsWith(`${name}-`))
    if (found === undefined)
        throw new Error(`no shape '${name}'`)
    return found
}

/**  the slide DOM of the first slide  */
const slideDoc = async (): Promise<ReturnType<typeof parseXml>> => {
    const part = (await stateOf(deck)).slides[0]?.part as string
    const zip = await JSZip.loadAsync(readFileSync(deck))
    return parseXml(await (zip.file(part) as JSZip.JSZipObject).async("string"))
}

/**  an element of the first slide by name prefix  */
const node = async (name: string): Promise<Element> => {
    const cNvPr = elements(await slideDoc(), "p:cNvPr").find((el) => (el.getAttribute("name") ?? "") === name
        || (el.getAttribute("name") ?? "").startsWith(`${name}-`))
    if (cNvPr === undefined)
        throw new Error(`no element '${name}'`)
    return cNvPr.parentNode?.parentNode as Element
}

/**  the ends of a connector on the slide, in inches  */
const endsOf = async (name: string): Promise<{ from: Point, to: Point }> => {
    const el = await node(name)
    const ends = connectorEnds(xfrmOf(el) as NonNullable<ReturnType<typeof xfrmOf>>)
    const inch = (p: Point): Point => {
        const q = toSlide(chainOf(el), p)
        return { x: Math.round(q.x / IN * 1000) / 1000, y: Math.round(q.y / IN * 1000) / 1000 }
    }
    return { from: inch(ends.from), to: inch(ends.to) }
}

describe("state reads groups and glue", () => {
    it("lists a group's children with their paths and slide frames", async () => {
        const group = await shape("Gruppe")
        expect(group.children?.map((c) => c.name)).toEqual([ "Kind A", "Kind B", "Innen" ])
        expect(await shape("Kind A")).toMatchObject({ path: [ "Gruppe", "Kind A" ], frame: { x: 1, y: 1, w: 1, h: 1 } })
        expect(await shape("Kind B")).toMatchObject({ path: [ "Gruppe", "Kind B" ], frame: { x: 3, y: 1, w: 1, h: 1 } })
        expect(await shape("Kind C")).toMatchObject({ path: [ "Gruppe", "Innen", "Kind C" ], frame: { x: 1, y: 2.25, w: 1, h: 0.25 } })
        expect((await shape("Kind C")).text).toBe("Kind C")
    })

    it("reads a connector's glue and path", async () => {
        expect(await shape("Pfeil")).toMatchObject({ type: "connector", route: "straight",
            from: { el: "Box", side: "bottom" }, to: { el: "Kreis", side: "top" } })
        expect(await shape("Bogen")).toMatchObject({ route: "elbow", from: { el: [ "Gruppe", "Kind B" ], side: "right" },
            to: { el: "Box", side: "left" } })
        const free = await shape("Frei")
        expect([ free.from, free.to ]).toEqual([ undefined, undefined ])
    })
})

describe("group children", () => {
    it("sets the text and frame of a child by its path, in slide coordinates", async () => {
        await apply(deck, [ { op: "el.set", slide: "0", name: [ "Gruppe", "Kind A" ], text: "neu", frame: { x: 1.5, y: 3, w: 0.5 } } ])
        const child = await shape("Kind A")
        expect(child.text).toBe("neu")
        expect(child.frame).toEqual({ x: 1.5, y: 3, w: 0.5, h: 1 })
        /*  the others stay; the group takes its children's bounds  */
        expect((await shape("Kind B")).frame).toEqual({ x: 3, y: 1, w: 1, h: 1 })
        expect((await shape("Gruppe")).frame).toEqual({ x: 1, y: 1, w: 3, h: 3 })
    })

    it("addresses a nested child and keeps a sibling's text", async () => {
        await apply(deck, [ { op: "el.set", slide: "0", name: [ "Gruppe", "Innen", "Kind C" ], fill: "accent2" } ])
        expect((await shape("Kind C")).fill).toBeDefined()
        expect((await shape("Kind A")).text).toBe("Kind A")
    })

    it("removes a child, not the last one of a group", async () => {
        await apply(deck, [ { op: "el.rm", slide: "0", name: [ "Gruppe", "Kind A" ] } ])
        expect((await shape("Gruppe")).children?.map((c) => c.name)).toEqual([ "Kind B", "Innen" ])
        expect(await failure(deck, [ { op: "el.rm", slide: "0", name: [ "Gruppe", "Innen", "Kind C" ] } ])).toBe("E_SCHEMA")
    })

    it("fails at plan time on an unknown path or a path through no group", async () => {
        const before = readFileSync(deck)
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: [ "Gruppe", "Kind X" ], text: "x" } ])).toBe("E_ADDR_NOTFOUND")
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: [ "Box", "Kind A" ], text: "x" } ])).toBe("E_ADDR_NOTFOUND")
        expect(await failure(deck, [ { op: "el.rm", slide: "0", name: [ "Nichts", "Kind A" ] } ])).toBe("E_ADDR_NOTFOUND")
        expect(readFileSync(deck).equals(before)).toBe(true)
    })

    it("replaces text in children, but not in one an earlier op set", async () => {
        const result = await applyResult(deck, [
            { op: "el.set", slide: "0", name: [ "Gruppe", "Kind A" ], text: "Kind A bleibt" },
            { op: "text.replace", find: "Kind", replace: "Teil" } ])
        expect((await shape("Kind A")).text).toBe("Teil A bleibt")
        expect((await shape("Kind B")).text).toBe("Teil B")
        expect((await shape("Kind C")).text).toBe("Teil C")
        expect(result.result.replacements?.[0]?.count).toBe(3)
    })
})

describe("glued connectors", () => {
    it("routes the connectors glued to a moved shape anew and names them", async () => {
        const result = await applyResult(deck, [ { op: "el.set", slide: "0", name: "Box", frame: { x: 7, y: 0.5 } } ])
        expect(result.result.rerouted).toEqual([ { index: 0, id: expect.any(Number) as number, connectors: [ "Pfeil", "Bogen" ] } ])
        expect(await endsOf("Pfeil")).toEqual({ from: { x: 8, y: 1.5 }, to: { x: 5.5, y: 4 } })
        expect(await endsOf("Bogen")).toEqual({ from: { x: 4, y: 1.5 }, to: { x: 7, y: 1 } })
        /*  the glue stays, the free line is untouched  */
        expect(await shape("Pfeil")).toMatchObject({ from: { el: "Box", side: "bottom" }, to: { el: "Kreis", side: "top" } })
        expect(await endsOf("Frei")).toEqual({ from: { x: 1, y: 5 }, to: { x: 3, y: 5 } })
    })

    it("reports the rerouted connectors on --dry-run", async () => {
        const result = await executeOps(deck, { ops: [ { op: "el.set", slide: "0", name: "Kreis", frame: { x: 2 } } ] } as never,
            { ...OPTS, dryRun: true })
        expect(result.result.rerouted?.[0]?.connectors).toEqual([ "Pfeil" ])
    })

    it("routes a connector glued to a group's child when the group moves", async () => {
        await apply(deck, [ { op: "el.set", slide: "0", name: "Gruppe", frame: { y: 2 } } ])
        expect(await endsOf("Bogen")).toEqual({ from: { x: 4, y: 2.5 }, to: { x: 6, y: 1.5 } })
    })

    it("glues a new connector to new and existing elements", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", name: "Ziel", shape: "ellipse", frame: { x: 9, y: 4, w: 1, h: 1 } },
            { type: "connector", name: "Neu", from: { el: "Kreis" }, to: { el: "Ziel", side: "left" }, route: "elbow", endArrow: "triangle" },
            { type: "connector", name: "Kurve", from: { el: [ "Gruppe", "Kind A" ], side: "bottom" }, to: [ 2, 6 ], route: "curved" } ] } ])
        expect(await shape("Neu")).toMatchObject({ type: "connector", route: "elbow", from: { el: "Kreis", side: "right" },
            to: { side: "left" } })
        expect(await endsOf("Neu")).toEqual({ from: { x: 6, y: 4.5 }, to: { x: 9, y: 4.5 } })
        expect(await shape("Kurve")).toMatchObject({ route: "curved", from: { el: [ "Gruppe", "Kind A" ], side: "bottom" } })
        expect(await endsOf("Kurve")).toEqual({ from: { x: 1.5, y: 2 }, to: { x: 2, y: 6 } })
        /*  a later move of an end routes it again  */
        await apply(deck, [ { op: "el.set", slide: "0", name: "Ziel", frame: { y: 5 } } ])
        expect((await endsOf("Neu")).to).toEqual({ x: 9, y: 5.5 })
    })

    it("routes a connector of the document when a later op moves its end", async () => {
        const result = await applyResult(deck, [
            { op: "el.add", slide: "0", elements: [ { type: "connector", name: "Spaet", from: { el: "Box", side: "right" },
                to: { el: "Kreis", side: "right" }, route: "elbow" } ] },
            { op: "el.set", slide: "0", name: "Kreis", frame: { x: 6.5 } } ])
        expect(result.result.rerouted?.[0]?.connectors).toContain("Spaet")
        expect(await endsOf("Spaet")).toEqual({ from: { x: 8, y: 1.5 }, to: { x: 7.5, y: 4.5 } })
        const geom = firstElement(await node("Spaet"), "a:prstGeom")
        expect(geom?.getAttribute("prst")).toBe("bentConnector3")
    })

    it("glues to a placeholder that inherits its frame, and follows it", async () => {
        await apply(deck, [
            { op: "slide.add", layout: "CONTENT", ref: "n", placeholders: { title: { text: "Neu" } } },
            { op: "el.add", slide: "$n", elements: [ { type: "shape", name: "Q", shape: "rect", frame: { x: 1, y: 6, w: 1, h: 0.5 } },
                { type: "connector", name: "Ph", from: { el: "Q", side: "top" }, to: { el: "PptcPh-0", side: "bottom" } } ] } ])
        const slide = (await stateOf(deck)).slides[1]
        expect(slide?.shapes.find((sh) => sh.placeholderKind === "title")?.frame).toBeNull()
        const info = await readTemplateInfo(await DeckArchive.open(deck))
        const frame = info.layouts.find((l) => l.name === slide?.layoutName)?.placeholders.find((p) => p.idx === 0)?.frame
        const doc = parseXml(await (await JSZip.loadAsync(readFileSync(deck))).file(slide?.part as string)?.async("string") as string)
        const el = elements(doc, "p:cNvPr").find((c) => (c.getAttribute("name") ?? "").startsWith("Ph-"))?.parentNode?.parentNode as Element
        const ends = connectorEnds(xfrmOf(el) as NonNullable<ReturnType<typeof xfrmOf>>)
        const inch = (v: number): number => Math.round(v / IN * 100) / 100
        expect([ inch(ends.from.x), inch(ends.from.y) ]).toEqual([ 1.5, 6 ])
        expect([ inch(ends.to.x), inch(ends.to.y) ]).toEqual([ (frame?.x ?? 0) + (frame?.w ?? 0) / 2, (frame?.y ?? 0) + (frame?.h ?? 0) ])
        /*  a new slide's placeholder moved in the document: the connector follows  */
        const result = await applyResult(deck, [
            { op: "slide.add", layout: "CONTENT", ref: "m" },
            { op: "el.add", slide: "$m", elements: [ { type: "shape", name: "R", shape: "rect", frame: { x: 1, y: 6, w: 1, h: 0.5 } },
                { type: "connector", name: "Ph2", from: { el: "R" }, to: { el: "PptcPh-0" } } ] },
            { op: "el.set", slide: "$m", name: "PptcPh-0", frame: { x: 4, y: 1, w: 4, h: 1 } } ])
        expect(result.result.rerouted?.[0]?.connectors).toEqual([ "Ph2" ])
    })

    it("routes a connector glued to a placeholder anew when a layout change moves the placeholder", async () => {
        await apply(deck, [
            { op: "slide.add", layout: "CONTENT", ref: "l", placeholders: { title: { text: "Layout" }, body: { text: "a\nb" } } },
            { op: "el.add", slide: "$l", elements: [ { type: "shape", name: "Ziel", shape: "rect", frame: { x: 10.5, y: 3, w: 2, h: 1 } },
                { type: "connector", name: "Lk", from: { el: "PptcPh-1", side: "right" }, to: { el: "Ziel", side: "left" } } ] } ])
        const result = await applyResult(deck, [ { op: "slide.fill", slide: "1", layout: "TWO_COLUMN" } ])
        expect(result.result.rerouted).toEqual([ { index: 1, id: expect.any(Number) as number, connectors: [ expect.stringMatching(/^Lk-/) ] } ])
        /*  from the right edge of the body as the new layout places it  */
        const slide = (await stateOf(deck)).slides[1]
        const info = await readTemplateInfo(await DeckArchive.open(deck))
        const frame = info.layouts.find((l) => l.name === slide?.layoutName)?.placeholders.find((p) => p.idx === 1)?.frame
        const doc = parseXml(await (await JSZip.loadAsync(readFileSync(deck))).file(slide?.part as string)?.async("string") as string)
        const el = elements(doc, "p:cNvPr").find((c) => (c.getAttribute("name") ?? "").startsWith("Lk-"))?.parentNode?.parentNode as Element
        const ends = connectorEnds(xfrmOf(el) as NonNullable<ReturnType<typeof xfrmOf>>)
        const inch = (v: number): number => Math.round(v / IN * 100) / 100
        expect([ inch(ends.from.x), inch(ends.from.y), inch(ends.to.x), inch(ends.to.y) ])
            .toEqual([ Math.round(((frame?.x ?? 0) + (frame?.w ?? 0)) * 100) / 100, Math.round(((frame?.y ?? 0) + (frame?.h ?? 0) / 2) * 100) / 100,
                10.5, 3.5 ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("routes an elbow out of and into sides facing away around both boxes, when added and when an end moves", async () => {
        /*  the corners of a connector's path on the slide, in inches  */
        const corners = async (name: string): Promise<Point[]> => {
            const el = await node(name)
            const geom = firstElement(el, "a:prstGeom") as Element
            const adj = elements(geom, "a:gd").map((gd) => Number((gd.getAttribute("fmla") ?? "").replace("val ", "")))
            return (connectorPath(xfrmOf(el) as NonNullable<ReturnType<typeof xfrmOf>>, geom.getAttribute("prst") ?? "", adj) ?? [])
                .map((p) => toSlide(chainOf(el), p)).map((p) => ({ x: Math.round(p.x / IN * 1000) / 1000, y: Math.round(p.y / IN * 1000) / 1000 }))
        }
        /*  whether a segment of a path runs through a box's inside  */
        const through = (path: Point[], b: { x: number, y: number, w: number, h: number }): boolean => path.slice(1).some((q, i) => {
            const p = path[i] as Point
            const cut = (u: number, v: number, lo: number, hi: number): boolean => Math.min(Math.max(u, v), hi) - Math.max(Math.min(u, v), lo) > 0.01
            return p.y === q.y ? p.y > b.y && p.y < b.y + b.h && cut(p.x, q.x, b.x, b.x + b.w)
                : p.x > b.x && p.x < b.x + b.w && cut(p.y, q.y, b.y, b.y + b.h)
        })
        const a = { x: 2, y: 3, w: 2, h: 1 }
        const b = { x: 7, y: 3.2, w: 2, h: 1 }
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "rect", name: "Links", frame: a, text: "A" },
            { type: "shape", shape: "rect", name: "Rechts", frame: b, text: "B" },
            { type: "connector", name: "Zurueck", from: { el: "Links", side: "left" }, to: { el: "Rechts", side: "right" }, route: "elbow" } ] } ])
        /*  out of A's left side, above both boxes (as near as below: the
            lesser way), into B's right side  */
        expect(firstElement(await node("Zurueck"), "a:prstGeom")?.getAttribute("prst")).toBe("bentConnector5")
        expect(await corners("Zurueck")).toEqual([ { x: 2, y: 3.5 }, { x: 1.75, y: 3.5 }, { x: 1.75, y: 2.75 }, { x: 9.25, y: 2.75 },
            { x: 9.25, y: 3.7 }, { x: 9, y: 3.7 } ])
        /*  B made smaller below A's middle: below both boxes now, the
            nearer way  */
        await apply(deck, [ { op: "el.set", slide: "0", name: "Rechts", frame: { y: 3.8, h: 0.4 } } ])
        const path = await corners("Zurueck")
        expect([ through(path, a), through(path, { ...b, y: 3.8, h: 0.4 }) ]).toEqual([ false, false ])
        expect(path).toEqual([ { x: 2, y: 3.5 }, { x: 1.75, y: 3.5 }, { x: 1.75, y: 4.45 }, { x: 9.25, y: 4.45 }, { x: 9.25, y: 4 },
            { x: 9, y: 4 } ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("loops an elbow and a curve between aligned boxes a quarter inch beyond their sides", async () => {
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT", ref: "t" }, { op: "el.add", slide: "$t", elements: [
            { type: "shape", shape: "rect", name: "Step1", frame: { x: 2, y: 2, w: 2.5, h: 0.9 }, text: "Step 1" },
            { type: "shape", shape: "rect", name: "Step2", frame: { x: 2, y: 4, w: 2.5, h: 0.9 }, text: "Step 2" },
            { type: "shape", shape: "rect", name: "Step3", frame: { x: 6, y: 4, w: 2.5, h: 0.9 }, text: "Step 3" },
            { type: "connector", name: "Retry", route: "elbow", from: { el: "Step2", side: "right" }, to: { el: "Step1", side: "right" },
                endArrow: "triangle" },
            { type: "connector", name: "Back", route: "curved", from: { el: "Step3", side: "bottom" }, to: { el: "Step2", side: "bottom" },
                endArrow: "triangle" } ] } ])
        const part = (await stateOf(deck)).slides[1]?.part as string
        const doc = parseXml(await (await JSZip.loadAsync(readFileSync(deck))).file(part)?.async("string") as string)
        const corners = (name: string): { prst: string | null, adj: number[], path: Point[] } => {
            const el = elements(doc, "p:cNvPr").find((c) => (c.getAttribute("name") ?? "").startsWith(name))?.parentNode?.parentNode as Element
            const geom = firstElement(el, "a:prstGeom") as Element
            const adj = elements(geom, "a:gd").map((gd) => Number((gd.getAttribute("fmla") ?? "").replace("val ", "")))
            const path = (connectorPath(xfrmOf(el) as NonNullable<ReturnType<typeof xfrmOf>>, (geom.getAttribute("prst") ?? "")
                .replace(/^curved/, "bent"), adj) ?? []).map((p) => ({ x: Math.round(p.x / IN * 1000) / 1000, y: Math.round(p.y / IN * 1000) / 1000 }))
            return { prst: geom.getAttribute("prst"), adj, path }
        }
        /*  the boxes' sides aligned: the box of each a point (1/72 inch)
            wide, the end a point beyond its side -- out of Step 2's right
            side, a quarter inch beyond both, into Step 1's; out of Step 3's
            bottom, below both, into Step 2's  */
        const retry = corners("Retry")
        expect([ retry.prst, retry.adj ]).toEqual([ "bentConnector3", [ 1900000 ] ])
        expect(retry.path).toEqual([ { x: 4.5, y: 4.45 }, { x: 4.764, y: 4.45 }, { x: 4.764, y: 2.45 }, { x: 4.514, y: 2.45 } ])
        const back = corners("Back")
        expect([ back.prst, back.adj ]).toEqual([ "curvedConnector3", [ 1900000 ] ])
        expect(back.path).toEqual([ { x: 7.25, y: 4.9 }, { x: 7.25, y: 5.164 }, { x: 3.25, y: 5.164 }, { x: 3.25, y: 4.914 } ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("leaves and enters sides on different axes facing away from ends aligned across them by a stub, around both boxes", async () => {
        const wide = { x: 1, y: 1, w: 4, h: 1 }
        const left = { x: 1, y: 3, w: 2, h: 1 }
        const low = { x: 6, y: 1.5, w: 2, h: 1 }
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT", ref: "t" }, { op: "el.add", slide: "$t", elements: [
            { type: "shape", shape: "rect", name: "Wide", frame: wide, text: "Wide" },
            { type: "shape", shape: "rect", name: "Left", frame: left, text: "Left" },
            { type: "shape", shape: "rect", name: "Low", frame: low, text: "Low" },
            { type: "connector", name: "Feedback", route: "elbow", from: { el: "Left", side: "right" }, to: { el: "Wide", side: "top" },
                endArrow: "triangle" },
            { type: "connector", name: "Around", route: "elbow", from: { el: "Wide", side: "left" }, to: { el: "Low", side: "top" },
                endArrow: "triangle" } ] } ])
        const part = (await stateOf(deck)).slides[1]?.part as string
        const doc = parseXml(await (await JSZip.loadAsync(readFileSync(deck))).file(part)?.async("string") as string)
        const corners = (name: string): { prst: string | null, path: Point[] } => {
            const el = elements(doc, "p:cNvPr").find((c) => (c.getAttribute("name") ?? "").startsWith(name))?.parentNode?.parentNode as Element
            const geom = firstElement(el, "a:prstGeom") as Element
            const adj = elements(geom, "a:gd").map((gd) => Number((gd.getAttribute("fmla") ?? "").replace("val ", "")))
            const path = (connectorPath(xfrmOf(el) as NonNullable<ReturnType<typeof xfrmOf>>, geom.getAttribute("prst") ?? "", adj) ?? [])
                .map((p) => ({ x: Math.round(p.x / IN * 1000) / 1000, y: Math.round(p.y / IN * 1000) / 1000 }))
            return { prst: geom.getAttribute("prst"), path }
        }
        const through = (path: Point[], b: { x: number, y: number, w: number, h: number }): boolean => path.slice(1).some((q, i) => {
            const p = path[i] as Point
            const cut = (u: number, v: number, lo: number, hi: number): boolean => Math.min(Math.max(u, v), hi) - Math.max(Math.min(u, v), lo) > 0.01
            return p.y === q.y ? p.y > b.y && p.y < b.y + b.h && cut(p.x, q.x, b.x, b.x + b.w)
                : p.x > b.x && p.x < b.x + b.w && cut(p.y, q.y, b.y, b.y + b.h)
        })

        /*  the sites aligned across the axes: the box of each a point
            wide on that axis, the end a point off its site -- out of
            Left's right side, up beyond Wide's right, above it, down into
            its top; out of Wide's left side by a stub, up above it,
            across, down into Low's top (not a line through Wide)  */
        const feedback = corners("Feedback")
        expect(feedback).toEqual({ prst: "bentConnector4", path: [ { x: 3, y: 3.5 }, { x: 5.25, y: 3.5 }, { x: 5.25, y: 0.75 },
            { x: 3.014, y: 0.75 }, { x: 3.014, y: 1 } ] })
        const around = corners("Around")
        expect(around).toEqual({ prst: "bentConnector4", path: [ { x: 1, y: 1.5 }, { x: 0.75, y: 1.5 }, { x: 0.75, y: 0.75 }, { x: 7, y: 0.75 },
            { x: 7, y: 1.486 } ] })
        for (const path of [ feedback.path, around.path ])
            expect([ wide, left, low ].map((b) => through(path, b))).toEqual([ false, false, false ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("leaves a connector lying in a moved group with both ends in it", async () => {
        await craftSlide(deck, 0, (xml) => xml.replace("<p:sp><p:nvSpPr><p:cNvPr id=\"902\"",
            cxn(905, "Innen-Pfeil", "straightConnector1", [ 2, 1, 2, 0 ], {}, [ 901, 3 ], [ 902, 1 ]) + "<p:sp><p:nvSpPr><p:cNvPr id=\"902\""))
        const result = await applyResult(deck, [ { op: "el.set", slide: "0", name: "Gruppe", frame: { x: 2 } } ])
        expect(result.result.rerouted?.[0]?.connectors).toEqual([ "Bogen" ])
        expect(await endsOf("Innen-Pfeil")).toEqual({ from: { x: 3, y: 1.5 }, to: { x: 4, y: 1.5 } })
    })

    it("unglues the connectors of a removed end, which keep their place", async () => {
        const warnings = await apply(deck, [ { op: "el.rm", slide: "0", name: "Kreis" } ]) as { code: string }[]
        expect(warnings.map((w) => w.code)).toContain("W_CONNECTOR_UNGLUED")
        const pfeil = await shape("Pfeil")
        expect(pfeil.from).toMatchObject({ el: "Box" })
        expect(pfeil.to).toBeUndefined()
        expect(await endsOf("Pfeil")).toEqual({ from: { x: 7, y: 2 }, to: { x: 5.5, y: 4 } })
    })

    it("rejects a frame on a glued connector and glue to a group or a table", async () => {
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: "Pfeil", frame: { x: 1 } } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "connector", from: { el: "Gruppe" }, to: [ 1, 1 ] } ] } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "connector", from: { el: "Fehlt" }, to: [ 1, 1 ] } ] } ])).toBe("E_ADDR_NOTFOUND")
    })

    it("rejects the removal of an element a connector of the document glues to", async () => {
        expect(await failure(deck, [
            { op: "el.add", slide: "0", elements: [ { type: "connector", name: "Weg", from: { el: "Box" }, to: { el: "Kreis" } } ] },
            { op: "el.rm", slide: "0", name: "Kreis" } ])).toBe("E_SCHEMA")
    })
})

describe("rename and dash", () => {
    it("renames an element; later ops address the new name", async () => {
        await apply(deck, [
            { op: "el.set", slide: "0", name: "Box", rename: "Kasten" },
            { op: "el.set", slide: "0", name: "Kasten", text: "umbenannt" },
            { op: "el.set", slide: "0", name: [ "Gruppe", "Kind B" ], rename: "Rechts" },
            { op: "el.set", slide: "0", name: [ "Gruppe", "Rechts" ], fill: "FF0000" } ])
        expect((await shape("Kasten")).text).toBe("umbenannt")
        expect((await shape("Rechts"))).toMatchObject({ path: [ "Gruppe", "Rechts" ], fill: "FF0000" })
        /*  glue goes by shape id: it stays  */
        expect(await shape("Pfeil")).toMatchObject({ from: { el: "Kasten" } })
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: "Box", text: "x" } ])).toBe("E_ADDR_NOTFOUND")
    })

    it("rejects a name another element is addressed by", async () => {
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: "Box", rename: "Kreis" } ])).toBe("E_ADDR_AMBIGUOUS")
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: [ "Gruppe", "Kind A" ], rename: "Kind B" } ]))
            .toBe("E_ADDR_AMBIGUOUS")
        /*  a name at the top level is free inside a group  */
        await apply(deck, [ { op: "el.set", slide: "0", name: [ "Gruppe", "Kind A" ], rename: "Box" } ])
    })

    it("gives an element of the document its exact name", async () => {
        await apply(deck, [
            { op: "el.add", slide: "0", elements: [ { type: "textbox", name: "Tmp", frame: { x: 9, y: 6, w: 2, h: 0.5 }, text: "t" } ] },
            { op: "el.set", slide: "0", name: "Tmp", rename: "Fertig" },
            { op: "el.set", slide: "0", name: "Fertig", text: "fertig" } ])
        expect(flat((await stateOf(deck)).slides[0]?.shapes ?? []).find((s) => s.name === "Fertig")?.text).toBe("fertig")
    })

    it("writes and reads a border dash", async () => {
        await apply(deck, [
            { op: "el.add", slide: "0", elements: [ { type: "shape", name: "Strich", shape: "rect", frame: { x: 9, y: 1, w: 2, h: 1 },
                border: "333333", dash: "sysDot" } ] },
            { op: "el.set", slide: "0", name: "Box", dash: "longDashDot" },
            { op: "el.set", slide: "0", name: "Pfeil", dash: "dash" } ])
        expect((await shape("Strich")).dash).toBe("sysDot")
        expect((await shape("Box")).dash).toBe("longDashDot")
        expect(elements(await node("Box"), "a:prstDash").map((d) => d.getAttribute("val"))).toEqual([ "lgDashDot" ])
        expect((await shape("Pfeil")).dash).toBe("dash")
        expect(await failure(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "rect", frame: { x: 1, y: 1, w: 1, h: 1 }, dash: "dot" } ] } ])).toBe("E_SCHEMA")
    })
})

describe("connector guard", () => {
    /**  the deck's zip with the first slide's XML edited  */
    const tampered = async (edit: (xml: string) => string): Promise<JSZip> => {
        const zip = await JSZip.loadAsync(readFileSync(deck))
        const part = (await stateOf(deck)).slides[0]?.part as string
        zip.file(part, edit(await (zip.file(part) as JSZip.JSZipObject).async("string")))
        return zip
    }

    it("blocks a connector's geometry or glue that changes unasked", async () => {
        const before = await JSZip.loadAsync(readFileSync(deck))
        const part = (await stateOf(deck)).slides[0]?.part as string
        const expects: SlideExpect[] = [ { source: part, label: "D", notes: false, assets: "any" } ]
        expect((await verifyContent(before, before, expects)).blocked).toEqual([])

        /*  a moved connector, a re-pointed glue: blocked unless declared  */
        const moved = await tampered((xml) => xml.replace("<a:off x=\"5029200\" y=\"1828800\"/>", "<a:off x=\"1\" y=\"1828800\"/>"))
        expect((await verifyContent(before, moved, expects)).blocked.some((f) => f.includes("connector 'Pfeil'"))).toBe(true)
        expect((await verifyContent(before, moved, [ { ...expects[0] as SlideExpect, connectors: [ 920 ] } ])).blocked).toEqual([])
        const repointed = await tampered((xml) => xml.replace("<a:endCxn id=\"911\" idx=\"0\"/>", "<a:endCxn id=\"901\" idx=\"0\"/>"))
        expect((await verifyContent(before, repointed, expects)).blocked.some((f) => f.includes("connector 'Pfeil'"))).toBe(true)

        /*  glue to a shape still on the slide may not go; to one that left, it may  */
        const unglued = await tampered((xml) => xml.replace("<a:endCxn id=\"911\" idx=\"0\"/>", ""))
        expect((await verifyContent(before, unglued, expects)).blocked.some((f) => f.includes("connector 'Pfeil'"))).toBe(true)
        const left = await tampered((xml) => xml.replace("<a:endCxn id=\"911\" idx=\"0\"/>", "").replace("id=\"911\"", "id=\"999\""))
        expect((await verifyContent(before, left, expects)).blocked).toEqual([])
    })
})
