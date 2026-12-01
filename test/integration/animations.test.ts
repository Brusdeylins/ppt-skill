/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: slide animations (`p:timing`) stay valid. A shape leaving
**  a slide takes exactly its animation effects and build entries along
**  (the timing goes only when nothing is left), every other node keeps its
**  bytes; verify flags an animation naming a missing shape, and an input
**  deck carrying one is repaired (W_REPAIRED); edits, copies and shape-id
**  repairs keep the animation targets valid.
*/

import { beforeEach, describe, expect, it } from "vitest"
import { readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import JSZip from "jszip"
import type { Document } from "@xmldom/xmldom"
import { verifyFile } from "../../src/engine/verify.js"
import { elements, serializeXml } from "../../src/engine/xml.js"
import { TMP, apply, craftSlide, freshDeck, png, shapeNamed, slideDoc, stateOf } from "../util/elements.js"

const PICTURE = path.join(TMP, "animations.png")
const OTHER = path.join(TMP, "animations-other.png")

/**  one click effect as PowerPoint writes it: a click group, its effect
     group and the effect (Appear: a `p:set`, by paragraph with a text
     range; Fade: a `p:set` and a `p:animEffect`)  */
const clickEffect = (ids: number, spid: string, kind: "appear" | "fade", para: boolean): string => {
    const tgt = para ? `<p:spTgt spid="${spid}"><p:txEl><p:pRg st="0" end="0"/></p:txEl></p:spTgt>` : `<p:spTgt spid="${spid}"/>`
    const set = `<p:set><p:cBhvr><p:cTn id="${ids + 3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>`
        + `<p:tgtEl>${tgt}</p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>`
        + "<p:to><p:strVal val=\"visible\"/></p:to></p:set>"
    const fade = kind === "fade"
        ? `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="${ids + 4}" dur="500"/><p:tgtEl>${tgt}</p:tgtEl></p:cBhvr></p:animEffect>` : ""
    return `<p:par><p:cTn id="${ids}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>`
        + `<p:par><p:cTn id="${ids + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>`
        + `<p:par><p:cTn id="${ids + 2}" presetID="${kind === "fade" ? 10 : 1}" presetClass="entr" presetSubtype="0" fill="hold" `
        + "grpId=\"0\" nodeType=\"clickEffect\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst>"
        + `<p:childTnLst>${set}${fade}</p:childTnLst></p:cTn></p:par>`
        + "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"
}

/**  the timing PowerPoint writes for two click effects -- Fade on the
     picture, Appear by paragraph on the text box -- with their build list  */
const timing = (pic: string, box: string): string =>
    "<p:timing><p:tnLst><p:par><p:cTn id=\"1\" dur=\"indefinite\" restart=\"never\" nodeType=\"tmRoot\"><p:childTnLst>"
    + "<p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"2\" dur=\"indefinite\" nodeType=\"mainSeq\"><p:childTnLst>"
    + clickEffect(3, pic, "fade", false) + clickEffect(10, box, "appear", true)
    + "</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt=\"onPrev\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>"
    + "<p:nextCondLst><p:cond evt=\"onNext\" delay=\"0\"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>"
    + "</p:childTnLst></p:cTn></p:par></p:tnLst>"
    + `<p:bldLst><p:bldP spid="${box}" grpId="0" build="p"/></p:bldLst></p:timing>`

let deck: string

/**  the shape id of an element of the first slide  */
const idOf = (doc: Document, name: string): string =>
    elements(shapeNamed(doc, name), "p:cNvPr")[0]?.getAttribute("id") ?? ""

/**  the serialized effect `p:par` animating a shape id, null when none  */
const effectOf = (doc: Document, spid: string): string | null => {
    const par = elements(doc, "p:par").find((p) => elements(p, "p:cTn")[0]?.hasAttribute("presetClass") === true
        && elements(p, "p:spTgt").some((t) => t.getAttribute("spid") === spid))
    return par === undefined ? null : serializeXml(par as unknown as Document)
}

/**  the serialized timing of a slide, null when it has none  */
const timingOf = (doc: Document): string | null => {
    const t = elements(doc, "p:timing")[0]
    return t === undefined ? null : serializeXml(t as unknown as Document)
}

/**  the spids the animations of a slide name  */
const spids = (doc: Document): string[] =>
    [ "p:spTgt", "p:bldP" ].flatMap((tag) => elements(doc, tag)).map((el) => el.getAttribute("spid") ?? "")

/**  the W_REPAIRED messages of an apply  */
const repaired = (warnings: unknown[]): string[] =>
    (warnings as { code: string, message: string }[]).filter((w) => w.code === "W_REPAIRED").map((w) => w.message)

/**  slide 0 (title "Animiert", a picture "Bild", a text box "Text" with
     two paragraphs) carries the two click effects; slide 1 is a plain one  */
beforeEach(async () => {
    writeFileSync(PICTURE, png(800, 600))
    writeFileSync(OTHER, png(600, 800))
    deck = await freshDeck(`animations-${Math.random().toString(36).slice(2)}.pptx`)
    await apply(deck, [
        { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "Animiert" } }, ref: "anim" },
        { op: "el.add", slide: "$anim", elements: [
            { type: "image", path: PICTURE, frame: { x: 1, y: 2, w: 3, h: 2 }, name: "Bild" },
            { type: "textbox", text: "erste Zeile\nzweite Zeile", frame: { x: 5, y: 2, w: 3, h: 1 }, name: "Text" }
        ] },
        { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "Ruhig" } } }
    ])
    const doc = await slideDoc(deck, 0)
    const [ pic, box ] = [ idOf(doc, "Bild"), idOf(doc, "Text") ]
    await craftSlide(deck, 0, (xml) => xml.replace("</p:clrMapOvr>", `</p:clrMapOvr>${timing(pic, box)}`))
    expect(await verifyFile(deck)).toEqual([])
})

describe("el.rm of animated shapes", () => {
    it("removes exactly the effect of the removed shape and keeps the other byte-identical", async () => {
        const before = await slideDoc(deck, 0)
        const [ pic, box ] = [ idOf(before, "Bild"), idOf(before, "Text") ]
        const kept = effectOf(before, box)
        expect(kept).not.toBeNull()
        const warnings = await apply(deck, [ { op: "el.rm", slide: "0", name: "Bild" } ])
        expect(repaired(warnings)).toEqual([])
        const after = await slideDoc(deck, 0)
        expect(effectOf(after, pic)).toBeNull()
        expect(effectOf(after, box)).toBe(kept)
        expect(spids(after)).toEqual([ box, box ])
        /*  the empty click group of the removed effect went with it  */
        expect(elements(after, "p:cTn").map((c) => c.getAttribute("id"))).toEqual([ "1", "2", "10", "11", "12", "13" ])
        expect(elements(after, "p:prevCondLst")).toHaveLength(1)
    })

    it("removes the build entry with the text shape's effect", async () => {
        const box = idOf(await slideDoc(deck, 0), "Text")
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Text" } ])
        const after = await slideDoc(deck, 0)
        expect(effectOf(after, box)).toBeNull()
        expect(elements(after, "p:bldLst")).toHaveLength(0)
        expect(elements(after, "p:spTgt")).toHaveLength(2)
    })

    it("drops the timing when nothing is left", async () => {
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Bild" }, { op: "el.rm", slide: "0", name: "Text" } ])
        expect(timingOf(await slideDoc(deck, 0))).toBeNull()
    })

    it("removes the effects of a removed group's shapes", async () => {
        const box = idOf(await slideDoc(deck, 0), "Text")
        await craftSlide(deck, 0, (xml) => xml.replace("</p:spTree>", "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"80\" name=\"Gruppe\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"
            + "<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id=\"81\" name=\"Innen\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:grpSp></p:spTree>")
            .replace(/<p:spTgt spid="\d+"\/>/g, "<p:spTgt spid=\"81\"/>"))
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Gruppe" } ])
        expect(spids(await slideDoc(deck, 0))).toEqual([ box, box ])
    })

    it("removes the interactive sequence a removed shape triggers", async () => {
        const doc = await slideDoc(deck, 0)
        const [ pic, box ] = [ idOf(doc, "Bild"), idOf(doc, "Text") ]
        const kept = effectOf(doc, box)
        /*  a click on the picture shows the text box (a trigger)  */
        const trigger = "<p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"40\" restart=\"whenNotActive\" fill=\"hold\" evtFilter=\"cancelBubble\" nodeType=\"interactiveSeq\">"
            + `<p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="${pic}"/></p:tgtEl></p:cond></p:stCondLst><p:endSync evt="end" delay="0">`
            + "<p:rtn val=\"all\"/></p:endSync><p:childTnLst><p:par><p:cTn id=\"41\" fill=\"hold\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst><p:childTnLst>"
            + "<p:par><p:cTn id=\"42\" presetID=\"1\" presetClass=\"emph\" presetSubtype=\"0\" fill=\"hold\" grpId=\"1\" nodeType=\"clickEffect\">"
            + "<p:stCondLst><p:cond delay=\"0\"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id=\"43\" dur=\"1\" fill=\"hold\"/>"
            + `<p:tgtEl><p:spTgt spid="${box}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>`
            + "<p:to><p:strVal val=\"visible\"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>"
            + `<p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="${pic}"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`
        await craftSlide(deck, 0, (xml) => xml.replace("</p:seq></p:childTnLst>", `</p:seq>${trigger}</p:childTnLst>`)
            .replace("</p:bldLst>", `<p:bldP spid="${box}" grpId="1" build="p"/></p:bldLst>`))
        expect(await verifyFile(deck)).toEqual([])
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Bild" } ])
        const after = await slideDoc(deck, 0)
        expect(elements(after, "p:seq")).toHaveLength(1)
        expect(effectOf(after, box)).toBe(kept)
        expect(elements(after, "p:bldP").map((b) => b.getAttribute("grpId"))).toEqual([ "0" ])
    })

    it("keeps untouched slides byte-identical", async () => {
        const part = ((await stateOf(deck)).slides[1] as { part: string }).part
        const was = await (await JSZip.loadAsync(readFileSync(deck))).file(part)?.async("nodebuffer")
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Bild" } ])
        const now = await (await JSZip.loadAsync(readFileSync(deck))).file(part)?.async("nodebuffer")
        expect(now?.equals(was as Buffer)).toBe(true)
    })
})

describe("verify and repair of animations naming a missing shape", () => {
    it("verify flags a hand-made dead target", async () => {
        await craftSlide(deck, 0, (xml) => xml.replace(/<p:spTgt spid="\d+"\/>/g, "<p:spTgt spid=\"999\"/>"))
        expect((await verifyFile(deck)).join(" ")).toContain("animation targets missing shape id 999")
    })

    it("repairs an input deck by removing only the dead effect (W_REPAIRED)", async () => {
        const box = idOf(await slideDoc(deck, 0), "Text")
        const kept = effectOf(await slideDoc(deck, 0), box)
        await craftSlide(deck, 0, (xml) => xml.replace(/<p:spTgt spid="\d+"\/>/g, "<p:spTgt spid=\"999\"/>"))
        const warnings = await apply(deck, [ { op: "slide.add", layout: "CONTENT" } ])
        expect(repaired(warnings).join(" ")).toContain("removed the animations of missing shape ids 999")
        const after = await slideDoc(deck, 0)
        expect(spids(after)).toEqual([ box, box ])
        expect(effectOf(after, box)).toBe(kept)
    })

    it("removes only the sound of an effect whose sound relationship is missing", async () => {
        const pic = idOf(await slideDoc(deck, 0), "Bild")
        const audio = "<p:audio><p:cMediaNode vol=\"80000\"><p:cTn id=\"30\" fill=\"hold\" display=\"0\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst></p:cTn>"
            + "<p:tgtEl><p:sndTgt r:embed=\"rIdGoneSnd\" name=\"applause.wav\"/></p:tgtEl></p:cMediaNode></p:audio>"
        await craftSlide(deck, 0, (xml) => xml.replace("</p:animEffect>", `</p:animEffect>${audio}`))
        const warnings = await apply(deck, [ { op: "slide.add", layout: "CONTENT" } ])
        expect(repaired(warnings).join(" ")).toContain("removed an animation")
        const after = await slideDoc(deck, 0)
        expect(elements(after, "p:audio")).toHaveLength(0)
        expect(effectOf(after, pic)).not.toBeNull()
    })

    it("removes only the sound of an effect whose sound file is missing (a dead relationship)", async () => {
        const pic = idOf(await slideDoc(deck, 0), "Bild")
        const part = (await stateOf(deck)).slides[0]?.part as string
        const zip = await JSZip.loadAsync(readFileSync(deck))
        const rels = `ppt/slides/_rels/${path.posix.basename(part)}.rels`
        zip.file(rels, (await zip.file(rels)?.async("string") ?? "").replace("</Relationships>",
            "<Relationship Id=\"rIdDeadSnd\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio\" "
            + "Target=\"../media/gone.wav\"/></Relationships>"))
        const audio = "<p:audio><p:cMediaNode vol=\"80000\"><p:cTn id=\"30\" fill=\"hold\" display=\"0\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst></p:cTn>"
            + "<p:tgtEl><p:sndTgt r:embed=\"rIdDeadSnd\" name=\"gone.wav\"/></p:tgtEl></p:cMediaNode></p:audio>"
        zip.file(part, (await zip.file(part)?.async("string") ?? "").replace("</p:animEffect>", `</p:animEffect>${audio}`))
        writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
        expect((await verifyFile(deck)).join(" ")).toContain("gone.wav")
        const warnings = await apply(deck, [ { op: "slide.add", layout: "CONTENT" } ])
        expect(repaired(warnings).join(" ")).toContain("removed an animation")
        const after = await slideDoc(deck, 0)
        expect(elements(after, "p:audio")).toHaveLength(0)
        expect(effectOf(after, pic)).not.toBeNull()
        expect(await (await JSZip.loadAsync(readFileSync(deck))).file(rels)?.async("string")).not.toContain("rIdDeadSnd")
    })
})

describe("edits keep the animations", () => {
    it("el.set text, image and frame leave the timing untouched", async () => {
        const was = timingOf(await slideDoc(deck, 0))
        await apply(deck, [
            { op: "el.set", slide: "0", name: "Text", text: "neu\nauch neu", frame: { x: 5, y: 3, w: 3, h: 1 } },
            { op: "el.set", slide: "0", name: "Bild", image: OTHER, frame: { x: 1, y: 3, w: 2, h: 3 } }
        ])
        const after = await slideDoc(deck, 0)
        expect(timingOf(after)).toBe(was)
        expect(spids(after).every((id) => [ idOf(after, "Bild"), idOf(after, "Text") ].includes(id))).toBe(true)
    })

    it("slide.copy keeps valid targets on the copy and the original", async () => {
        const was = timingOf(await slideDoc(deck, 0))
        await apply(deck, [ { op: "slide.copy", slide: "0" } ])
        const copy = await slideDoc(deck, 1)
        expect(timingOf(copy)).toBe(was)
        expect(timingOf(await slideDoc(deck, 0))).toBe(was)
        expect(spids(copy).every((id) => [ idOf(copy, "Bild"), idOf(copy, "Text") ].includes(id))).toBe(true)
    })

    it("a shape-id repair keeps every animation target on a shape", async () => {
        const before = await slideDoc(deck, 0)
        const [ pic, box ] = [ idOf(before, "Bild"), idOf(before, "Text") ]
        const was = timingOf(before)
        /*  a later shape repeating the picture's id: it is renumbered, the
            picture keeps its id and its animation  */
        await craftSlide(deck, 0, (xml) => xml.replace("</p:spTree>", `<p:sp><p:nvSpPr><p:cNvPr id="${pic}" name="Doppelt"/>`
            + "<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></p:spTree>"))
        const warnings = await apply(deck, [ { op: "el.set", slide: "0", name: "Text", text: "geändert" } ])
        expect(repaired(warnings).join(" ")).toContain("renumbered duplicate shape ids")
        const after = await slideDoc(deck, 0)
        expect(idOf(after, "Bild")).toBe(pic)
        expect(idOf(after, "Doppelt")).not.toBe(pic)
        expect(timingOf(after)).toBe(was)
        expect(spids(after)).toEqual([ pic, pic, box, box ])
    })

    for (const [ type, fill ] of [ [ "sldNum", { slideNumber: false } ], [ "ftr", { footer: "neu" } ] ] as const)
        it(`a footer-band placeholder removed or set anew (${type}) takes its animations along`, async () => {
            const doc = await slideDoc(deck, 0)
            const band = elements(doc, "p:sp").find((sp) => elements(sp, "p:ph")[0]?.getAttribute("type") === type)
            const id = band === undefined ? "" : elements(band, "p:cNvPr")[0]?.getAttribute("id") ?? ""
            expect(id).not.toBe("")
            await craftSlide(deck, 0, (xml) => xml.replace(/<p:spTgt spid="\d+"\/>/g, `<p:spTgt spid="${id}"/>`))
            const box = idOf(doc, "Text")
            const kept = effectOf(doc, box)
            await apply(deck, [ { op: "slide.fill", slide: "0", ...fill } ])
            const after = await slideDoc(deck, 0)
            expect(spids(after)).toEqual([ box, box ])
            expect(effectOf(after, box)).toBe(kept)
        })
})

describe("a click group losing its click effect", () => {
    it("makes its first remaining effect the click effect", async () => {
        const doc = await slideDoc(deck, 0)
        const [ pic, box ] = [ idOf(doc, "Bild"), idOf(doc, "Text") ]
        /*  one click: Fade on the picture, Appear on the text box with it  */
        const withEffect = "<p:par><p:cTn id=\"22\" presetID=\"1\" presetClass=\"entr\" presetSubtype=\"0\" fill=\"hold\" grpId=\"0\" "
            + "nodeType=\"withEffect\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr>"
            + "<p:cTn id=\"23\" dur=\"1\" fill=\"hold\"><p:stCondLst><p:cond delay=\"0\"/></p:stCondLst></p:cTn>"
            + `<p:tgtEl><p:spTgt spid="${box}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>`
            + "</p:cBhvr><p:to><p:strVal val=\"visible\"/></p:to></p:set></p:childTnLst></p:cTn></p:par>"
        const close = "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"
        const group = clickEffect(3, pic, "fade", false)
        expect(group.endsWith(close)).toBe(true)
        const both = group.slice(0, group.length - close.length) + withEffect + close
        await craftSlide(deck, 0, (xml) => xml.replace(/<p:timing>[\s\S]*<\/p:timing>/, timing(pic, box)
            .replace(clickEffect(3, pic, "fade", false) + clickEffect(10, box, "appear", true), both)
            .replace(/<p:bldLst>[\s\S]*<\/p:bldLst>/, "")))
        expect(await verifyFile(deck)).toEqual([])
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Bild" } ])
        const after = await slideDoc(deck, 0)
        const effects = elements(after, "p:cTn").filter((c) => c.hasAttribute("presetClass"))
        expect(effects.map((c) => [ c.getAttribute("id"), c.getAttribute("nodeType") ])).toEqual([ [ "22", "clickEffect" ] ])
        expect(spids(after)).toEqual([ box ])
    })
})
