/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: the layout change of an existing slide (slide.fill
**  `layout`, PowerPoint's Home > Layout). Placeholders matched by type and
**  idx keep their content and take the new layout's frame unless they
**  have their own; unmatched ones with content stay with the old layout's
**  frame, empty ones go; the op's fills and later ops address the new
**  layout; the other slides keep their bytes.
*/

import { beforeAll, describe, expect, it } from "vitest"
import { mkdirSync, readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import JSZip from "jszip"
import type { Element } from "@xmldom/xmldom"
import { buildEmptyDeck } from "../../src/engine/seed.js"
import { DeckArchive, readDeckState, readTemplateInfo } from "../../src/engine/reader.js"
import { executeOps, type ExecuteOptions } from "../../src/commands/apply.js"
import { PptcError } from "../../src/infra/errors.js"
import { inchToEmu, type Frame, type SlideInfo } from "../../src/core/model.js"
import { relTargets, relsPartOf } from "../../src/engine/parts.js"
import { elements, firstElement, parseXml } from "../../src/engine/xml.js"
import { fitImage } from "../../src/engine/image-size.js"
import { expectIntact } from "../util/integrity.js"

const here = path.dirname(fileURLToPath(import.meta.url))
const FIXTURE = path.join(here, "..", "fixtures", "neutral-template.pptx")
const TMP = path.join(here, "..", "tmp", "relayout")
const IMAGE = path.join(TMP, "landscape.png")

const opts: ExecuteOptions = { templatePath: null, dryRun: false, strict: false, expectRev: null, outFile: null, minFontPt: 8 }

/**  a PNG header of the given size (the engine reads only the header)  */
const png = (w: number, h: number): Buffer => {
    const b = Buffer.alloc(33)
    Buffer.from([ 0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a ]).copy(b, 0)
    b.writeUInt32BE(13, 8)
    b.write("IHDR", 12, "latin1")
    b.writeUInt32BE(w, 16)
    b.writeUInt32BE(h, 20)
    return b
}

let layoutFrames: Map<string, Map<number, Frame | null>>

/**  a fresh deck with the given ops applied  */
const deckWith = async (name: string, ops: unknown[]): Promise<string> => {
    const file = path.join(TMP, `${name}.pptx`)
    writeFileSync(file, await buildEmptyDeck(FIXTURE))
    await executeOps(file, { ops }, opts)
    return file
}

/**  apply ops, check the file, return the warnings  */
const apply = async (file: string, ops: unknown[]): Promise<string[]> => {
    const result = await executeOps(file, { ops }, opts)
    await expectIntact(file)
    return result.warnings.map((w) => w.code)
}

/**  the read model of a slide  */
const slideOf = async (file: string, index: number): Promise<SlideInfo> =>
    (await readDeckState(await DeckArchive.open(file))).slides[index] as SlideInfo

/**  the slide DOM's top-level placeholders by name: ph type, idx, own xfrm (EMU)  */
const placeholdersOf = async (file: string, index: number): Promise<Map<string, { type: string, idx: number,
    xfrm: number[] | null, el: Element }>> => {
    const zip = await JSZip.loadAsync(readFileSync(file))
    const part = (await slideOf(file, index)).part
    const doc = parseXml(await (zip.file(part) as JSZip.JSZipObject).async("string"))
    const out = new Map<string, { type: string, idx: number, xfrm: number[] | null, el: Element }>()
    for (const el of [ ...elements(doc, "p:sp"), ...elements(doc, "p:pic"), ...elements(doc, "p:graphicFrame") ]) {
        const ph = firstElement(el, "p:ph")
        if (ph === null)
            continue
        const off = firstElement(el, "a:off")
        const ext = firstElement(el, "a:ext")
        out.set(firstElement(el, "p:cNvPr")?.getAttribute("name") ?? "", {
            type: ph.getAttribute("type") ?? "obj",
            idx: Number(ph.getAttribute("idx") ?? "0"),
            xfrm: off === null || ext === null ? null : [ off.getAttribute("x"), off.getAttribute("y"),
                ext.getAttribute("cx"), ext.getAttribute("cy") ].map(Number),
            el
        })
    }
    return out
}

/**  the layout part a slide's relationship points at  */
const layoutPartOf = async (file: string, index: number): Promise<string> => {
    const zip = await JSZip.loadAsync(readFileSync(file))
    const part = (await slideOf(file, index)).part
    const rels = parseXml(await (zip.file(relsPartOf(part)) as JSZip.JSZipObject).async("string"))
    const layout = relTargets(part, rels, zip).filter((r) => r.kind === "slideLayout")
    expect(layout).toHaveLength(1)
    return layout[0]?.target ?? ""
}

/**  a frame in inches as EMU  */
const emu = (f: Frame | null | undefined): number[] =>
    f === null || f === undefined ? [] : [ f.x, f.y, f.w, f.h ].map(inchToEmu)

/**  a content slide: title and body  */
const CONTENT_SLIDE = { op: "slide.add", layout: "CONTENT", placeholders: {
    title: { text: "Agenda" }, body: { text: "First point\nSecond point" } } }

beforeAll(async () => {
    mkdirSync(TMP, { recursive: true })
    writeFileSync(IMAGE, png(1600, 900))
    const info = await readTemplateInfo(await DeckArchive.open(FIXTURE))
    layoutFrames = new Map(info.layouts.map((l) => [ l.name, new Map(l.placeholders.map((p) => [ p.idx, p.frame ])) ]))
})

describe("slide.fill layout", () => {
    it("title and body -> two content: the content stays, the second column comes empty; a later apply fills it", async () => {
        const file = await deckWith("two-content", [ CONTENT_SLIDE ])
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "TWO_COLUMN" } ])
        const slide = await slideOf(file, 0)
        expect(slide.layoutName).toBe("TWO_COLUMN")
        expect(slide.title).toBe("Agenda")
        const phs = await placeholdersOf(file, 0)
        expect(phs.get("PptcPh-0")?.type).toBe("title")
        expect(phs.get("PptcPh-1")).toMatchObject({ type: "obj", idx: 1 })
        expect(slide.shapes.find((s) => s.name === "PptcPh-1")?.text).toBe("First point\nSecond point")
        /*  the new layout's second column comes empty, as PowerPoint shows it  */
        expect(phs.get("PptcPh-2")).toMatchObject({ type: "obj", idx: 2 })
        expect(phs.get("PptcPh-2")?.el.nodeName).toBe("p:sp")
        expect(slide.shapes.find((s) => s.name === "PptcPh-2")?.text).toBeNull()
        expect(await layoutPartOf(file, 0)).toBe("ppt/slideLayouts/slideLayout4.xml")
        /*  the left column of the new layout is narrower: the body follows  */
        expect(phs.get("PptcPh-1")?.el.getElementsByTagName("p:spPr")[0]?.getElementsByTagName("a:xfrm").length ?? 0).toBe(0)
        /*  a later, separate apply fills it like any placeholder  */
        await apply(file, [ { op: "slide.fill", slide: "0", placeholders: { "2": { text: "Right column" } } } ])
        expect((await slideOf(file, 0)).shapes.find((s) => s.name === "PptcPh-2")?.text).toBe("Right column")
    })

    it("-> title only: the body stays as content with the old layout's frame", async () => {
        const file = await deckWith("title-only", [ CONTENT_SLIDE ])
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "Title Only" } ])
        const slide = await slideOf(file, 0)
        expect(slide.layoutName).toBe("Title Only")
        expect(slide.title).toBe("Agenda")
        const phs = await placeholdersOf(file, 0)
        expect(phs.get("PptcPh-1")?.xfrm).toEqual(emu(layoutFrames.get("CONTENT")?.get(1)))
        expect(slide.shapes.find((s) => s.name === "PptcPh-1")?.text).toBe("First point\nSecond point")
    })

    it("-> blank: an empty title goes, footer band stays", async () => {
        const file = await deckWith("blank", [ { op: "slide.add", layout: "CONTENT", placeholders: { body: { text: "Only body" } },
            slideNumber: true } ])
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "DEFAULT" } ])
        const phs = await placeholdersOf(file, 0)
        expect(phs.has("PptcPh-0")).toBe(false)
        expect(phs.get("PptcPh-1")?.xfrm).toEqual(emu(layoutFrames.get("CONTENT")?.get(1)))
        expect([ ...phs.values() ].find((p) => p.type === "sldNum")?.idx).toBe(12)
    })

    it("an empty placeholder without counterpart goes with the edits the document planned for it", async () => {
        const file = await deckWith("empty-edited", [ { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "Leer" } } } ])
        await apply(file, [
            { op: "el.set", slide: "0", name: "PptcPh-1", altText: "unused", zOrder: "back" },
            { op: "slide.fill", slide: "0", layout: "Title Only" }
        ])
        const phs = await placeholdersOf(file, 0)
        expect(phs.has("PptcPh-1")).toBe(false)
        expect(phs.has("PptcPh-0")).toBe(true)
        await expect(executeOps(file, { ops: [ { op: "el.set", slide: "0", name: "PptcPh-1", altText: "x" } ] }, opts))
            .rejects.toMatchObject({ code: "E_ADDR_NOTFOUND" })
    })

    it("a removed placeholder takes exactly its animation along", async () => {
        const file = await deckWith("animated", [ { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "Anim" } } } ])
        const appear = (id: number, spid: string): string =>
            `<p:par><p:cTn id="${id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>`
            + `<p:par><p:cTn id="${id + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>`
            + `<p:par><p:cTn id="${id + 2}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">`
            + "<p:stCondLst><p:cond delay=\"0\"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr>"
            + `<p:cTn id="${id + 3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>`
            + `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>`
            + "</p:cBhvr><p:to><p:strVal val=\"visible\"/></p:to></p:set></p:childTnLst></p:cTn></p:par>"
            + "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"
        const zip = await JSZip.loadAsync(readFileSync(file))
        const part = (await slideOf(file, 0)).part
        const phs = await placeholdersOf(file, 0)
        const id = (name: string): string => firstElement(phs.get(name)?.el as Element, "p:cNvPr")?.getAttribute("id") ?? ""
        const timing = "<p:timing><p:tnLst><p:par><p:cTn id=\"1\" dur=\"indefinite\" restart=\"never\" nodeType=\"tmRoot\"><p:childTnLst>"
            + "<p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"2\" dur=\"indefinite\" nodeType=\"mainSeq\"><p:childTnLst>"
            + appear(3, id("PptcPh-0")) + appear(10, id("PptcPh-1"))
            + "</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"
        zip.file(part, (await (zip.file(part) as JSZip.JSZipObject).async("string")).replace("</p:clrMapOvr>", `</p:clrMapOvr>${timing}`))
        writeFileSync(file, await zip.generateAsync({ type: "nodebuffer" }))
        await expectIntact(file)
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "Title Only" } ])
        const after = parseXml(await (await JSZip.loadAsync(readFileSync(file))).file(part)?.async("string") ?? "")
        expect(elements(after, "p:spTgt").map((t) => t.getAttribute("spid"))).toEqual([ id("PptcPh-0") ])
    })

    it("-> picture layout: the text goes into the caption, the op's image fills the new picture placeholder", async () => {
        const file = await deckWith("to-picture", [ CONTENT_SLIDE ])
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "PICTURE", placeholders: { image: { image: IMAGE } } } ])
        const slide = await slideOf(file, 0)
        expect(slide.layoutName).toBe("PICTURE")
        const phs = await placeholdersOf(file, 0)
        /*  pptc's own placeholder names follow the idx  */
        expect(phs.get("PptcPh-2")).toMatchObject({ type: "body", idx: 2 })
        expect(slide.shapes.find((s) => s.name === "PptcPh-2")?.text).toBe("First point\nSecond point")
        const pic = phs.get("PptcPh-1")
        expect(pic).toMatchObject({ type: "pic", idx: 1 })
        expect(pic?.el.nodeName).toBe("p:pic")
        expect(pic?.xfrm).toEqual(emu(layoutFrames.get("PICTURE")?.get(1)))
    })

    it("an empty picture placeholder comes; a later apply fills it; the footer band is not created", async () => {
        const file = await deckWith("empty-picture", [ { ...CONTENT_SLIDE, slideNumber: false, date: false } ])
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "PICTURE" } ])
        let phs = await placeholdersOf(file, 0)
        expect(phs.get("PptcPh-1")).toMatchObject({ type: "pic", idx: 1 })
        expect(phs.get("PptcPh-1")?.el.nodeName).toBe("p:sp")
        expect([ ...phs.values() ].some((p) => p.type === "sldNum" || p.type === "dt")).toBe(false)
        await apply(file, [ { op: "slide.fill", slide: "0", placeholders: { image: { image: IMAGE } } } ])
        phs = await placeholdersOf(file, 0)
        expect(phs.get("PptcPh-1")?.el.nodeName).toBe("p:pic")
        expect(phs.get("PptcPh-1")?.xfrm).toEqual(emu(layoutFrames.get("PICTURE")?.get(1)))
    })

    it("picture layout -> content: the picture takes the content frame and is cropped anew; an empty caption goes", async () => {
        const file = await deckWith("from-picture", [ { op: "slide.add", layout: "PICTURE", placeholders: {
            title: { text: "Photo" }, image: { image: IMAGE } } } ])
        const before = await placeholdersOf(file, 0)
        expect(before.get("PptcPh-1")?.xfrm).toEqual(emu(layoutFrames.get("PICTURE")?.get(1)))
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "CONTENT" } ])
        const phs = await placeholdersOf(file, 0)
        const pic = phs.get("PptcPh-1")
        expect(pic).toMatchObject({ type: "obj", idx: 1 })
        expect(pic?.xfrm).toEqual(emu(layoutFrames.get("CONTENT")?.get(1)))
        const [ x, y, w, h ] = emu(layoutFrames.get("CONTENT")?.get(1)) as [ number, number, number, number ]
        const src = firstElement(pic?.el as Element, "a:srcRect")
        const crop = fitImage({ x, y, w, h }, { w: 1600, h: 900 }, "crop")
        expect(crop).not.toBeNull()
        expect(Object.fromEntries([ "l", "t", "r", "b" ].map((a) => [ a, Number(src?.getAttribute(a) ?? "0") ])))
            .toEqual(crop)
        expect(phs.has("PptcPh-2")).toBe(false)
        expect((await slideOf(file, 0)).title).toBe("Photo")
    })

    it("a placeholder with a frame of its own keeps it", async () => {
        const file = await deckWith("own-frame", [ CONTENT_SLIDE ])
        await apply(file, [ { op: "el.set", slide: "0", name: "PptcPh-1", frame: { x: 1, y: 2, w: 5, h: 3 } } ])
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "TWO_COLUMN" } ])
        const phs = await placeholdersOf(file, 0)
        expect(phs.get("PptcPh-1")).toMatchObject({ idx: 1, xfrm: [ 1, 2, 5, 3 ].map(inchToEmu) })
    })

    it("unmatched content stays: two content -> content keeps the right column", async () => {
        const file = await deckWith("unmatched", [ { op: "slide.add", layout: "TWO_COLUMN", placeholders: {
            title: { text: "Compare" }, "1": { text: "Left" }, "2": { text: "Right" } } } ])
        const warnings = await apply(file, [ { op: "slide.fill", slide: "0", layout: "CONTENT" } ])
        const slide = await slideOf(file, 0)
        expect(slide.shapes.find((s) => s.name === "PptcPh-1")?.text).toBe("Left")
        expect(slide.shapes.find((s) => s.name === "PptcPh-2")?.text).toBe("Right")
        const phs = await placeholdersOf(file, 0)
        /*  its frame of its own (the layout's, cloned with the slide)  */
        expect(phs.get("PptcPh-2")).toMatchObject({ idx: 2, xfrm: [ 4648200, 1600200, 4038600, 4525963 ] })
        /*  the kept column lies over the new content placeholder  */
        expect(warnings).toContain("W_ELEMENT_OVERLAP")
    })

    it("fills of the same op address the new layout; a later el.set the new placeholder", async () => {
        const file = await deckWith("same-op", [ CONTENT_SLIDE ])
        await apply(file, [
            { op: "slide.fill", slide: "0", layout: "TWO_COLUMN", placeholders: { "2": { text: "Right column" } } },
            { op: "el.set", slide: "0", name: "PptcPh-2", text: "Right column, revised" }
        ])
        const slide = await slideOf(file, 0)
        expect(slide.shapes.find((s) => s.name === "PptcPh-2")?.text).toBe("Right column, revised")
        expect((await placeholdersOf(file, 0)).get("PptcPh-2")).toMatchObject({ type: "obj", idx: 2 })
        /*  and in a later apply  */
        await apply(file, [ { op: "el.set", slide: "0", name: "PptcPh-2", text: "Again" } ])
        expect((await slideOf(file, 0)).shapes.find((s) => s.name === "PptcPh-2")?.text).toBe("Again")
    })

    it("a later op of the document fills a placeholder of the new layout", async () => {
        const file = await deckWith("later-fill", [ CONTENT_SLIDE ])
        await apply(file, [
            { op: "slide.fill", slide: "0", layout: "TWO_COLUMN" },
            { op: "slide.fill", slide: "0", placeholders: { "2": { text: "Later" } } }
        ])
        expect((await slideOf(file, 0)).shapes.find((s) => s.name === "PptcPh-2")?.text).toBe("Later")
    })

    it("the state round trip reports the new layout; changing back restores the placeholders", async () => {
        const file = await deckWith("round-trip", [ CONTENT_SLIDE ])
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "Section Header" } ])
        let slide = await slideOf(file, 0)
        expect(slide.layoutName).toBe("Section Header")
        expect(slide.layoutIndex).toBe((await readTemplateInfo(await DeckArchive.open(file))).layouts
            .findIndex((l) => l.name === "Section Header"))
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "CONTENT" } ])
        slide = await slideOf(file, 0)
        expect(slide.layoutName).toBe("CONTENT")
        expect(slide.title).toBe("Agenda")
        expect((await placeholdersOf(file, 0)).get("PptcPh-1")).toMatchObject({ type: "obj", idx: 1 })
    })

    it("two layout changes in one document, and on a copy", async () => {
        const file = await deckWith("twice", [ CONTENT_SLIDE ])
        await apply(file, [
            { op: "slide.fill", slide: "0", layout: "TWO_COLUMN", placeholders: { "2": { text: "Right" } } },
            { op: "slide.copy", slide: "0", ref: "copy" },
            { op: "slide.fill", slide: "0", layout: "Title Only" },
            { op: "slide.fill", slide: "$copy", layout: "CONTENT" }
        ])
        const first = await slideOf(file, 0)
        expect(first.layoutName).toBe("Title Only")
        expect(first.shapes.map((s) => s.text)).toEqual(expect.arrayContaining([ "Agenda", "First point\nSecond point", "Right" ]))
        const copy = await slideOf(file, 1)
        expect(copy.layoutName).toBe("CONTENT")
        expect(copy.shapes.find((s) => s.name === "PptcPh-2")?.text).toBe("Right")
    })

    it("earlier ops of the document follow the renamed placeholder", async () => {
        const file = await deckWith("earlier-ops", [ CONTENT_SLIDE ])
        await apply(file, [
            { op: "el.set", slide: "0", name: "PptcPh-1", fontColor: "C00000" },
            { op: "text.replace", find: "Second", replace: "Zweiter" },
            { op: "slide.fill", slide: "0", layout: "PICTURE" },
            { op: "el.set", slide: "0", name: "PptcPh-2", altText: "Caption" }
        ])
        const caption = (await slideOf(file, 0)).shapes.find((s) => s.name === "PptcPh-2")
        expect(caption).toMatchObject({ placeholderIdx: 2, text: "First point\nZweiter point", fontColor: "C00000", altText: "Caption" })
    })

    it("a connector the document glued to the renamed placeholder stays glued to it", async () => {
        const file = await deckWith("planned-glue", [ CONTENT_SLIDE ])
        await apply(file, [
            { op: "el.add", slide: "0", elements: [ { type: "shape", name: "Ziel", shape: "rect", frame: { x: 10.5, y: 3, w: 2, h: 1 } },
                { type: "connector", name: "Lk", from: { el: "PptcPh-1", side: "bottom" }, to: { el: "Ziel", side: "bottom" } } ] },
            { op: "slide.fill", slide: "0", layout: "PICTURE" }
        ])
        const slide = await slideOf(file, 0)
        const lk = slide.shapes.find((s) => s.name.startsWith("Lk"))
        /*  the body became the caption PptcPh-2; PptcPh-1 is the new
            picture placeholder  */
        expect(slide.shapes.find((s) => s.name === "PptcPh-2")?.text).toBe("First point\nSecond point")
        expect(lk?.from).toEqual({ el: "PptcPh-2", side: "bottom" })
    })

    it("a placeholder without counterpart whose idx the new layout uses takes a fresh one", async () => {
        const file = await deckWith("fresh-idx", [ { op: "slide.add", layout: "PICTURE", placeholders: {
            title: { text: "Photo" }, image: { image: IMAGE }, "2": { text: "Caption" } } } ])
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "Title and Vertical Text" } ])
        const phs = await placeholdersOf(file, 0)
        /*  the picture stays (the vertical text placeholder takes no
            picture); the caption takes the text placeholder idx 1  */
        expect(phs.get("PptcPh-13")).toMatchObject({ type: "pic", idx: 13, xfrm: emu(layoutFrames.get("PICTURE")?.get(1)) })
        expect(phs.get("PptcPh-1")).toMatchObject({ type: "body", idx: 1 })
        expect((await slideOf(file, 0)).shapes.find((s) => s.name === "PptcPh-1")?.text).toBe("Caption")
        expect(new Set([ ...phs.values() ].map((p) => p.idx)).size).toBe(phs.size)
    })

    it("a table in a content placeholder keeps its frame and its place", async () => {
        const file = await deckWith("table", [ { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "Numbers" } } },
            { op: "el.add", slide: "0", elements: [ { type: "table", name: "Tab", frame: { x: 1, y: 2, w: 6 },
                data: { rows: [ [ "a", "b" ], [ "c", "d" ] ] } } ] } ])
        /*  as PowerPoint writes it: the table in the content placeholder  */
        const zip = await JSZip.loadAsync(readFileSync(file))
        const part = (await slideOf(file, 0)).part
        const xml = (await (zip.file(part) as JSZip.JSZipObject).async("string"))
            .replace(/<p:sp\b[^>]*><p:nvSpPr><p:cNvPr id="\d+" name="PptcPh-1"\/>[\s\S]*?<\/p:sp>/, "")
            .replace(/(<p:nvGraphicFramePr>[\s\S]*?<p:nvPr>)/, "$1<p:ph idx=\"1\"/>")
        expect(xml).not.toContain("PptcPh-1")
        expect(xml).toContain("<p:nvPr><p:ph idx=\"1\"/>")
        zip.file(part, xml)
        writeFileSync(file, await zip.generateAsync({ type: "nodebuffer" }))
        await expectIntact(file)
        const before = [ ...(await placeholdersOf(file, 0)).entries() ].find(([ n ]) => n.startsWith("Tab"))?.[1]
        expect(before?.xfrm).not.toBeNull()
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "TWO_COLUMN" } ])
        let phs = await placeholdersOf(file, 0)
        let tab = [ ...phs.entries() ].find(([ n ]) => n.startsWith("Tab"))?.[1]
        expect(tab).toMatchObject({ type: "obj", idx: 1, xfrm: before?.xfrm })
        /*  the placeholder the table holds takes no text  */
        await expect(executeOps(file, { ops: [ { op: "slide.fill", slide: "0", placeholders: { "1": { text: "x" } } } ] }, opts))
            .rejects.toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("holds a table") })
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "Title Only" } ])
        phs = await placeholdersOf(file, 0)
        tab = [ ...phs.entries() ].find(([ n ]) => n.startsWith("Tab"))?.[1]
        expect(tab).toMatchObject({ idx: 1, xfrm: before?.xfrm })
        expect((await slideOf(file, 0)).shapes.find((s) => s.type === "table")?.table).toEqual([ [ "a", "b" ], [ "c", "d" ] ])
    })

    it("text that no longer fits is reported", async () => {
        const long = Array.from({ length: 12 }, (_, i) => `Point ${i + 1} with some more words`).join("\n")
        const file = await deckWith("overflow", [ { op: "slide.add", layout: "CONTENT", placeholders: { body: { text: long } } } ])
        expect(await apply(file, [ { op: "slide.fill", slide: "0", layout: "Section Header" } ])).toContain("W_TEXT_OVERFLOW")
    })

    it("the other slides keep their bytes", async () => {
        const file = await deckWith("bytes", [ CONTENT_SLIDE, CONTENT_SLIDE, CONTENT_SLIDE ])
        const zip = await JSZip.loadAsync(readFileSync(file))
        const state = await readDeckState(await DeckArchive.open(file))
        const others = state.slides.filter((s) => s.index !== 1).flatMap((s) => [ s.part, relsPartOf(s.part) ])
        const before = await Promise.all(others.map(async (p) => await (zip.file(p) as JSZip.JSZipObject).async("nodebuffer")))
        await apply(file, [ { op: "slide.fill", slide: "1", layout: "TWO_COLUMN" } ])
        const after = await JSZip.loadAsync(readFileSync(file))
        for (const [ i, p ] of others.entries())
            expect((await (after.file(p) as JSZip.JSZipObject).async("nodebuffer")).equals(before[i] as Buffer), p).toBe(true)
        expect((await slideOf(file, 1)).layoutName).toBe("TWO_COLUMN")
    })

    it("a placeholder holding a picture after a layout change takes no text (E_SCHEMA), also in the same document", async () => {
        const file = await deckWith("text-into-picture", [ { op: "slide.add", layout: "PICTURE", placeholders: {
            title: { text: "Photo" }, image: { image: IMAGE } } } ])
        const bytes = readFileSync(file)
        const holds = { code: "E_SCHEMA", message: expect.stringContaining("holds a picture") }
        await expect(executeOps(file, { ops: [ { op: "slide.fill", slide: "0", layout: "CONTENT",
            placeholders: { body: { text: "lost" } } } ] }, opts)).rejects.toMatchObject(holds)
        await expect(executeOps(file, { ops: [ { op: "slide.fill", slide: "0", layout: "CONTENT" },
            { op: "slide.fill", slide: "0", placeholders: { "1": { text: "lost" } } } ] }, opts)).rejects.toMatchObject(holds)
        expect(readFileSync(file).equals(bytes)).toBe(true)
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "CONTENT" } ])
        await expect(executeOps(file, { ops: [ { op: "slide.fill", slide: "0", placeholders: { body: { text: "lost" } } } ] }, opts))
            .rejects.toMatchObject(holds)
        await expect(executeOps(file, { ops: [ { op: "el.set", slide: "0", name: "PptcPh-1", text: "lost" } ] }, opts))
            .rejects.toMatchObject({ code: "E_SCHEMA" })
        /*  the title still takes text  */
        await apply(file, [ { op: "slide.fill", slide: "0", placeholders: { title: { text: "New" } } } ])
        expect((await slideOf(file, 0)).title).toBe("New")
    })

    it("a placeholder a layout change creates inherits its frame from the layout", async () => {
        const file = await deckWith("created-inherits", [ CONTENT_SLIDE ])
        await apply(file, [ { op: "slide.fill", slide: "0", layout: "Comparison" } ])
        const phs = await placeholdersOf(file, 0)
        const created = [ ...phs.entries() ].filter(([ n ]) => n === "PptcPh-3" || n === "PptcPh-4")
        expect(created).toHaveLength(2)
        for (const [ , ph ] of created)
            expect(ph.xfrm).toBeNull()
        expect((await slideOf(file, 0)).shapes.find((s) => s.name === "PptcPh-3")?.frame).toBeNull()
    })

    it("chained layout changes: an earlier orphan the newest layout takes is checked against its placeholders", async () => {
        const file = await deckWith("chained-orphan", [ { op: "slide.add", layout: "PICTURE", placeholders: {
            title: { text: "Photo" }, image: { image: IMAGE }, body: { text: "Caption" } } } ])
        const result = await executeOps(file, { ops: [ { op: "slide.fill", slide: "0", layout: "CONTENT" },
            { op: "slide.fill", slide: "0", layout: "TWO_COLUMN" } ] }, { ...opts, dryRun: true })
        const overlaps = result.warnings.filter((w) => w.code === "W_ELEMENT_OVERLAP" && w.element === "PptcPh-2")
        /*  the caption keeps its frame across both changes: it covers the
            content placeholder (first change) and the left column (second)  */
        expect(overlaps.map((w) => w.message)).toEqual([ expect.stringContaining("~5.0 in"), expect.stringContaining("~2.5 in") ])
    })

    it("an unknown layout fails with E_ADDR_NOTFOUND, a slide added in the document with E_SCHEMA", async () => {
        const file = await deckWith("errors", [ CONTENT_SLIDE ])
        const bytes = readFileSync(file)
        await expect(executeOps(file, { ops: [ { op: "slide.fill", slide: "0", layout: "NO_SUCH_LAYOUT" } ] }, opts))
            .rejects.toMatchObject({ code: "E_ADDR_NOTFOUND" })
        await expect(executeOps(file, { ops: [ { op: "slide.fill", slide: "0", layout: 99 } ] }, opts))
            .rejects.toBeInstanceOf(PptcError)
        await expect(executeOps(file, { ops: [ { op: "slide.add", layout: "CONTENT", ref: "new" },
            { op: "slide.fill", slide: "$new", layout: "TWO_COLUMN" } ] }, opts)).rejects.toMatchObject({ code: "E_SCHEMA" })
        expect(readFileSync(file).equals(bytes)).toBe(true)
    })
})
