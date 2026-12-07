/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: theme colors resolve through the slide's master. When the
**  first theme part of the archive belongs to the notes master, `state`
**  reports the colors of the slide master's theme (as PowerPoint renders
**  them), `tx1`/`bg1` go through the master's color map and a slide's
**  color map override, and the template info and the generator's palette
**  take the same theme. A theme color variant (lighter, darker: lumMod,
**  lumOff) reads as the color it shows.
*/

import { beforeAll, describe, expect, it } from "vitest"
import { readFileSync, writeFileSync } from "node:fs"
import JSZip from "jszip"
import { DeckArchive, readTemplateInfo } from "../../src/engine/reader.js"
import { readPalette } from "../../src/engine/elements.js"
import { apply, freshDeck, stateOf } from "../util/elements.js"
import type { FillInfo } from "../../src/core/model.js"

const MASTER = "ppt/slideMasters/slideMaster1.xml"

let deck: string
let slidePart: string

/**  rewrite parts of the deck  */
const edit = async (edits: Record<string, (xml: string) => string>): Promise<void> => {
    const zip = await JSZip.loadAsync(readFileSync(deck))
    for (const [ part, fn ] of Object.entries(edits))
        zip.file(part, fn(await (zip.file(part) as JSZip.JSZipObject).async("string")))
    writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
}

/**  set one slot of a theme's color scheme  */
const slot = (xml: string, name: string, hex: string): string =>
    xml.replace(new RegExp(`<a:${name}>[\\s\\S]*?</a:${name}>`), `<a:${name}><a:srgbClr val="${hex}"/></a:${name}>`)

/**  the fill state reports for a shape of the first slide  */
const fills = async (): Promise<Record<string, FillInfo | undefined>> => {
    const shapes = (await stateOf(deck)).slides[0]?.shapes ?? []
    return Object.fromEntries([ "A4", "A5", "T1", "B1" ].map((n) =>
        [ n, shapes.find((sh) => sh.name.startsWith(`${n}-`))?.fill ]))
}

beforeAll(async () => {
    deck = await freshDeck("theme-master.pptx")
    await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "el.add", slide: "0", elements: [
        [ "A4", "accent4" ], [ "A5", "accent5" ], [ "T1", "tx1" ], [ "B1", "bg1" ]
    ].map(([ name, fill ], i) => ({ type: "shape", name, shape: "rect", frame: { x: 1 + 2 * i, y: 1, w: 1.5, h: 1 }, fill })) } ])
    slidePart = (await stateOf(deck)).slides[0]?.part as string

    /*  the master's theme becomes theme2.xml, the notes master's (with
        other colors) theme1.xml -- the first theme part of the archive  */
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const text = async (part: string): Promise<string> => await (zip.file(part) as JSZip.JSZipObject).async("string")
    const master = await text("ppt/theme/theme1.xml")
    const notes = await text("ppt/theme/theme2.xml")
    expect(await text("ppt/slideMasters/_rels/slideMaster1.xml.rels")).toContain("../theme/theme1.xml")
    expect(await text("ppt/notesMasters/_rels/notesMaster1.xml.rels")).toContain("../theme/theme2.xml")
    await edit({
        "ppt/theme/theme1.xml": () => slot(slot(slot(slot(notes, "accent4", "DDDDDD"), "accent5", "AAAAAA"), "dk1", "333333"), "lt1", "EEEEEE"),
        "ppt/theme/theme2.xml": () => slot(slot(master, "accent4", "00B050"), "accent5", "0070C0"),
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": (xml) => xml.replace("../theme/theme1.xml", "../theme/theme2.xml"),
        "ppt/notesMasters/_rels/notesMaster1.xml.rels": (xml) => xml.replace("../theme/theme2.xml", "../theme/theme1.xml")
    })
})

describe("theme colors through the slide master", () => {
    it("resolve against the master's theme, not the first theme part", async () => {
        expect(await fills()).toEqual({ A4: "00B050", A5: "0070C0", T1: "000000", B1: "FFFFFF" })
        const info = await readTemplateInfo(await DeckArchive.open(deck))
        expect([ info.colors.accent4, info.colors.accent5 ]).toEqual([ "00B050", "0070C0" ])
        const palette = await readPalette(await JSZip.loadAsync(readFileSync(deck)), slidePart)
        expect([ palette.accent4, palette.dk1, palette.lt1 ]).toEqual([ "00B050", "000000", "FFFFFF" ])
    })

    it("map tx1/bg1 through the master's color map and the slide's override", async () => {
        await edit({ [MASTER]: (xml) => xml.replace(/<p:clrMap [^>]*\/>/,
            "<p:clrMap bg1=\"dk1\" tx1=\"lt1\" bg2=\"dk2\" tx2=\"lt2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\""
            + " accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>") })
        expect(await fills()).toEqual({ A4: "00B050", A5: "0070C0", T1: "FFFFFF", B1: "000000" })
        const zip = await JSZip.loadAsync(readFileSync(deck))
        expect(await (zip.file(slidePart) as JSZip.JSZipObject).async("string")).toContain("<a:masterClrMapping/>")
        await edit({ [slidePart]: (xml) => xml.replace("<a:masterClrMapping/>",
            "<a:overrideClrMapping bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\""
            + " accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>") })
        expect(await fills()).toEqual({ A4: "00B050", A5: "0070C0", T1: "000000", B1: "FFFFFF" })
    })

    it("read a theme color variant as the color it shows (lighter, darker)", async () => {
        /*  PowerPoint's variants of the Office 2007 accent1 4F81BD:
            darker 25% 376092, lighter 40% 95B3D7, lighter 80% DCE6F2  */
        await edit({ "ppt/theme/theme2.xml": (xml) => slot(xml, "accent4", "4F81BD"), [slidePart]: (xml) => xml
            .replace("<a:schemeClr val=\"accent4\"/>", "<a:schemeClr val=\"accent4\"><a:lumMod val=\"75000\"/></a:schemeClr>")
            .replace("<a:schemeClr val=\"accent5\"/>", "<a:srgbClr val=\"4F81BD\"><a:lumMod val=\"60000\"/><a:lumOff val=\"40000\"/></a:srgbClr>")
            .replace("<a:schemeClr val=\"bg1\"/>", "<a:schemeClr val=\"accent4\"><a:lumMod val=\"20000\"/><a:lumOff val=\"80000\"/></a:schemeClr>") })
        expect(await fills()).toMatchObject({ A4: "376092", A5: "95B3D7", B1: "DCE6F2" })
    })
})
