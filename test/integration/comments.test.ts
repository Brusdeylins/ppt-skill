/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: review comments -- comment.add writes PowerPoint's modern
**  comments (the authors part related from the presentation, a comment
**  part per slide with its content type, named by the slide's extension
**  list; an author once by name; replies in a comment's reply list) on
**  kept, new and copied slides (a copy with a creation id of its own,
**  its comments with GUIDs of their own);
**  `state` reads modern and classic comments
**  back; a reply to a missing comment, a slide with classic comments and
**  a missing author fail at plan time; the content guard and verify
**  catch a comment that changed or appeared unasked, and an id used
**  twice in the deck; the ids a pptc 1.2 slide copy left twice are
**  repaired (W_REPAIRED).
*/

import { describe, expect, it } from "vitest"
import { readFileSync, writeFileSync } from "node:fs"
import JSZip from "jszip"
import { verifyFile } from "../../src/engine/verify.js"
import { verifyContent } from "../../src/engine/guard.js"
import { OpsDocumentSchema } from "../../src/schema/ops.js"
import { executeOps } from "../../src/commands/apply.js"
import { OPTS, apply, failure, freshDeck, stateOf } from "../util/elements.js"

/**  the parts of a deck by name  */
const partsOf = async (deck: string): Promise<JSZip> => await JSZip.loadAsync(readFileSync(deck))

/**  rewrite one part of a deck  */
const rewrite = async (deck: string, part: string, edit: (xml: string) => string): Promise<void> => {
    const zip = await partsOf(deck)
    zip.file(part, edit(await (zip.file(part) as JSZip.JSZipObject).async("string")))
    writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
}

describe("comment.add", () => {
    it("writes modern comments and replies that state reads back", async () => {
        const deck = await freshDeck("comments.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "slide.add", layout: "DEFAULT", ref: "b" },
            { op: "comment.add", slide: "$b", author: "Erika Muster", text: "Bitte prüfen.\nZweite Zeile." } ])
        await apply(deck, [ { op: "comment.add", slide: "1", author: "Max Beispiel", initials: "MB", text: "Erledigt.", replyTo: 0 },
            { op: "comment.add", slide: "0", author: "Erika Muster", text: "Titel fehlt." },
            { op: "comment.add", slide: "1", author: "Erika Muster", text: "Noch etwas." } ])
        const state = await stateOf(deck)
        expect(state.slides[0]?.comments).toEqual([ { author: "Erika Muster", initials: "EM", text: "Titel fehlt.", created: expect.any(String) } ])
        expect(state.slides[1]?.comments).toEqual([
            { author: "Erika Muster", initials: "EM", text: "Bitte prüfen.\nZweite Zeile.", created: expect.any(String),
                replies: [ { author: "Max Beispiel", initials: "MB", text: "Erledigt.", created: expect.any(String) } ] },
            { author: "Erika Muster", initials: "EM", text: "Noch etwas.", created: expect.any(String) } ])

        /*  the parts as PowerPoint writes them  */
        const zip = await partsOf(deck)
        const authors = await (zip.file("ppt/authors.xml") as JSZip.JSZipObject).async("string")
        expect([ ...authors.matchAll(/<p188:author /g) ].length).toBe(2)
        const ct = await (zip.file("[Content_Types].xml") as JSZip.JSZipObject).async("string")
        expect(ct).toContain("application/vnd.ms-powerpoint.authors+xml")
        expect([ ...ct.matchAll(/application\/vnd\.ms-powerpoint\.comments\+xml/g) ].length).toBe(2)
        const slide = await (zip.file(state.slides[1]?.part ?? "") as JSZip.JSZipObject).async("string")
        expect(slide).toMatch(/<p:ext uri="\{6950BFC3-D8DA-4A85-94F7-54DA5524770B\}"><p188:commentRel [^>]*r:id="rIdPptc\d+"/)
        expect(slide).toMatch(/<p14:creationId [^>]*val="\d+"/)
        const cm = Object.keys(zip.files).filter((f) => f.startsWith("ppt/comments/") && !f.endsWith("/"))
        expect(cm.length).toBe(2)
        const xml = await (zip.file(cm[0] as string) as JSZip.JSZipObject).async("string")
        expect(xml).toMatch(/<pc:sldMk cId="\d+" sldId="\d+"\/>/)
        expect(await verifyFile(deck)).toEqual([])

        /*  a copy keeps the comments, which state lists for it too  */
        await apply(deck, [ { op: "slide.copy", slide: "1" } ])
        const copied = await stateOf(deck)
        expect(copied.slides[2]?.comments?.length).toBe(2)
        const copyZip = await partsOf(deck)
        const copyRels = await (copyZip.file((copied.slides[2]?.part ?? "").replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels")) as JSZip.JSZipObject)
            .async("string")
        const copyCm = /Target="\.\.\/comments\/([^"]+)"/.exec(copyRels)?.[1] ?? ""
        expect(await (copyZip.file(`ppt/comments/${copyCm}`) as JSZip.JSZipObject).async("string"))
            .toContain(`sldId="${copied.slides[2]?.id ?? 0}"`)
    })

    it("fails at plan time on a reply to a missing comment, classic comments and a missing author", async () => {
        const deck = await freshDeck("comments-fail.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" } ])
        expect(await failure(deck, [ { op: "comment.add", slide: "0", author: "A B", text: "x", replyTo: 0 } ])).toBe("E_ADDR_NOTFOUND")
        /*  the comments the document adds before count  */
        const other = await freshDeck("comments-fail-2.pptx")
        await apply(other, [ { op: "slide.add", layout: "DEFAULT" } ])
        expect(await failure(other, [ { op: "comment.add", slide: "0", author: "A B", text: "x" },
            { op: "comment.add", slide: "0", author: "C D", text: "y", replyTo: 0 } ])).toBeNull()
        expect(OpsDocumentSchema.safeParse({ ops: [ { op: "comment.add", slide: "0", text: "x" } ] }).success).toBe(false)
        expect(OpsDocumentSchema.safeParse({ ops: [ { op: "comment.add", slide: "0", text: "x", author: " " } ] }).success).toBe(false)

        /*  a classic comment part on the slide  */
        const state = await stateOf(deck)
        const part = state.slides[0]?.part as string
        const zip = await partsOf(deck)
        zip.file("ppt/comments/comment1.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            + "<p:cmLst xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
            + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
            + "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">"
            + "<p:cm authorId=\"0\" dt=\"2020-01-01T10:00:00.000\" idx=\"1\"><p:pos x=\"10\" y=\"10\"/><p:text>Alt.</p:text></p:cm></p:cmLst>")
        zip.file("ppt/commentAuthors.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
            + "<p:cmAuthorLst xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\">"
            + "<p:cmAuthor id=\"0\" name=\"Klassik\" initials=\"K\" lastIdx=\"1\" clrIdx=\"0\"/></p:cmAuthorLst>")
        const rels = part.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels")
        zip.file(rels, (await (zip.file(rels) as JSZip.JSZipObject).async("string")).replace("</Relationships>",
            "<Relationship Id=\"rIdC1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" "
            + "Target=\"../comments/comment1.xml\"/></Relationships>"))
        const presRels = "ppt/_rels/presentation.xml.rels"
        zip.file(presRels, (await (zip.file(presRels) as JSZip.JSZipObject).async("string")).replace("</Relationships>",
            "<Relationship Id=\"rIdA1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors\" "
            + "Target=\"commentAuthors.xml\"/></Relationships>"))
        zip.file("[Content_Types].xml", (await (zip.file("[Content_Types].xml") as JSZip.JSZipObject).async("string")).replace("</Types>",
            "<Override PartName=\"/ppt/comments/comment1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.comments+xml\"/>"
            + "<Override PartName=\"/ppt/commentAuthors.xml\" "
            + "ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml\"/></Types>"))
        writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
        expect((await stateOf(deck)).slides[0]?.comments).toEqual([ { author: "Klassik", initials: "K", text: "Alt.",
            created: "2020-01-01T10:00:00.000", legacy: true } ])
        expect(await failure(deck, [ { op: "comment.add", slide: "0", author: "A B", text: "x" } ])).toBe("E_SCHEMA")
    })

    it("verify catches a comment whose author is missing", async () => {
        const deck = await freshDeck("comments-verify.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "comment.add", slide: "0", author: "A B", text: "x" } ])
        await rewrite(deck, "ppt/authors.xml", (xml) => xml.replace(/<p188:author [^>]*\/>/, ""))
        expect((await verifyFile(deck)).join(" ")).toMatch(/names an author/)
    })

    it("verify catches a comment id used twice and a comment part the slide does not name", async () => {
        const deck = await freshDeck("comments-verify-ids.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "comment.add", slide: "0", author: "A B", text: "eins" },
            { op: "comment.add", slide: "0", author: "A B", text: "zwei", replyTo: 0 } ])
        expect(await verifyFile(deck)).toEqual([])
        const zip = await partsOf(deck)
        const cmPart = Object.keys(zip.files).find((f) => f.startsWith("ppt/comments/") && !f.endsWith("/")) as string
        const slidePart = (await stateOf(deck)).slides[0]?.part as string
        const id = /<p188:cm [^>]*id="(\{[^}]+\})"/.exec(await (zip.file(cmPart) as JSZip.JSZipObject).async("string"))?.[1] as string
        await rewrite(deck, cmPart, (xml) => xml.replace(/(<p188:reply [^>]*id=")\{[^}]+\}"/, `$1${id}"`))
        expect(await verifyFile(deck)).toEqual([ `${cmPart}: comment id ${id} is used twice` ])
        await rewrite(deck, slidePart, (xml) => xml.replace(/<p188:commentRel [^>]*\/>/, ""))
        expect(await verifyFile(deck)).toEqual([ `${cmPart}: comment id ${id} is used twice`,
            `${slidePart}: its comment part ${cmPart} is not named by the slide's extension list` ])
    })

    it("gives every comment and reply of an apply a creation time of its own, in op order", async () => {
        const deck = await freshDeck("comments-times.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "comment.add", slide: "0", author: "A B", text: "eins" },
            { op: "comment.add", slide: "0", author: "C D", text: "zwei" }, { op: "comment.add", slide: "0", author: "A B", text: "drei", replyTo: 0 },
            { op: "comment.add", slide: "0", author: "C D", text: "vier" } ])
        const zip = await partsOf(deck)
        const part = Object.keys(zip.files).find((f) => f.startsWith("ppt/comments/") && !f.endsWith("/")) as string
        const xml = await (zip.file(part) as JSZip.JSZipObject).async("string")
        /*  in document order: eins (its reply drei inside), zwei, vier  */
        const times = [ ...xml.matchAll(/created="([^"]+)"/g) ].map((m) => Date.parse(m[1] as string))
        expect(times).toHaveLength(4)
        const [ eins, drei, zwei, vier ] = times as [ number, number, number, number ]
        expect([ eins < zwei, zwei < drei, drei < vier ]).toEqual([ true, true, true ])
    })

    it("gives every slide copy a creation id of its own, its comments naming it", async () => {
        const deck = await freshDeck("comments-copy-ids.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT", ref: "a" }, { op: "slide.add", layout: "DEFAULT" },
            { op: "comment.add", slide: "$a", author: "A B", text: "eins" }, { op: "comment.add", slide: "1", author: "A B", text: "zwei" } ])
        await apply(deck, [ { op: "slide.copy", slide: "0" }, { op: "slide.copy", slide: "0", ref: "k" },
            { op: "comment.add", slide: "$k", author: "C D", text: "drei" },
            { op: "slide.morph", from: "1", changes: [] } ])
        const state = await stateOf(deck)
        const zip = await partsOf(deck)
        const text = async (part: string): Promise<string> => await (zip.file(part) as JSZip.JSZipObject).async("string")
        const ids: string[] = []
        for (const slide of state.slides) {
            const xml = await text(slide.part)
            const id = /<p14:creationId [^>]*val="(\d+)"/.exec(xml)?.[1] ?? ""
            ids.push(id)
            const rels = await text(slide.part.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels"))
            const cm = /Target="\.\.\/comments\/([^"]+)"/.exec(rels)?.[1] ?? ""
            const monikers = [ ...(await text(`ppt/comments/${cm}`)).matchAll(/<pc:sldMk cId="(\d+)" sldId="(\d+)"\/>/g) ]
            expect(monikers.length).toBeGreaterThan(0)
            for (const m of monikers)
                expect([ m[1], m[2] ]).toEqual([ id, String(slide.id) ])
        }
        expect(ids.every((id) => /^\d+$/.test(id))).toBe(true)
        expect(new Set(ids).size).toBe(state.slides.length)
        expect(await verifyFile(deck)).toEqual([])

        /*  the same input, the same ids  */
        const again = await freshDeck("comments-copy-ids-2.pptx")
        await apply(again, [ { op: "slide.add", layout: "DEFAULT", ref: "a" }, { op: "slide.add", layout: "DEFAULT" },
            { op: "comment.add", slide: "$a", author: "A B", text: "eins" }, { op: "comment.add", slide: "1", author: "A B", text: "zwei" } ])
        await apply(again, [ { op: "slide.copy", slide: "0" }, { op: "slide.copy", slide: "0", ref: "k" },
            { op: "comment.add", slide: "$k", author: "C D", text: "drei" },
            { op: "slide.morph", from: "1", changes: [] } ])
        const zip2 = await partsOf(again)
        const ids2: string[] = []
        for (const slide of (await stateOf(again)).slides)
            ids2.push(/<p14:creationId [^>]*val="(\d+)"/.exec(await (zip2.file(slide.part) as JSZip.JSZipObject).async("string"))?.[1] ?? "")
        expect(ids2).toEqual(ids)
    })

    it("gives the comments and replies a slide copy carries ids of their own; verify finds an id used on two slides", async () => {
        const deck = await freshDeck("comments-copy-guids.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "comment.add", slide: "0", author: "A B", text: "eins" },
            { op: "comment.add", slide: "0", author: "C D", text: "zwei", replyTo: 0 } ])
        const before = await partsOf(deck)
        await apply(deck, [ { op: "slide.copy", slide: "0", ref: "k" }, { op: "slide.morph", from: "0", ref: "m", changes: [] },
            { op: "comment.add", slide: "$k", author: "A B", text: "drei", replyTo: 0 } ])
        const state = await stateOf(deck)
        const zip = await partsOf(deck)
        const text = async (part: string): Promise<string> => await (zip.file(part) as JSZip.JSZipObject).async("string")
        const cmParts: string[] = []
        const ids: string[][] = []
        for (const slide of state.slides) {
            const rels = await text(slide.part.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels"))
            const cm = `ppt/comments/${/Target="\.\.\/comments\/([^"]+)"/.exec(rels)?.[1] ?? ""}`
            cmParts.push(cm)
            ids.push([ ...(await text(cm)).matchAll(/<p188:(?:cm|reply) id="(\{[^}]+\})"/g) ].map((m) => m[1] as string))
        }
        /*  the source keeps its ids, each copy has its own: every comment
            and reply once in the deck, the replies in their comments  */
        expect(ids.map((list) => list.length)).toEqual([ 2, 2, 3 ])
        expect(new Set(ids.flat()).size).toBe(7)
        expect(ids[0]).toEqual([ ...(await (before.file(cmParts[0] as string) as JSZip.JSZipObject).async("string"))
            .matchAll(/<p188:(?:cm|reply) id="(\{[^}]+\})"/g) ].map((m) => m[1]))
        expect(state.slides.map((sl) => sl.comments?.map((c) => [ c.text, ...(c.replies ?? []).map((r) => r.text) ])))
            .toEqual([ [ [ "eins", "zwei" ] ], [ [ "eins", "zwei" ] ], [ [ "eins", "zwei", "drei" ] ] ])
        expect(await verifyFile(deck)).toEqual([])

        /*  an id used on another slide too  */
        const id = ids[0]?.[0] as string
        await rewrite(deck, cmParts[2] as string, (xml) => xml.replace(/(<p188:cm id=")\{[^}]+\}"/, `$1${id}"`))
        expect(await verifyFile(deck)).toEqual([ `${cmParts[2] as string}: comment id ${id} is used twice` ])
    })

    it("repairs the comments a pptc 1.2 slide copy left with its source's GUIDs: fresh GUIDs, the copy's own creation id and monikers, "
        + "reported, the guard by places", async () => {
        const deck = await freshDeck("comments-dup-guids.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT", ref: "a" }, { op: "slide.add", layout: "DEFAULT" },
            { op: "comment.add", slide: "$a", author: "A B", text: "eins" }, { op: "comment.add", slide: "$a", author: "C D", text: "zwei", replyTo: 0 } ])
        await apply(deck, [ { op: "slide.copy", slide: "0" } ])
        /*  as pptc 1.2 copied it: the source's comment part as it was  */
        const cmOf = async (index: number): Promise<string> => {
            const part = (await stateOf(deck)).slides[index]?.part as string
            const rels = await ((await partsOf(deck)).file(part.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels")) as JSZip.JSZipObject)
                .async("string")
            return `ppt/comments/${/Target="\.\.\/comments\/([^"]+)"/.exec(rels)?.[1] ?? ""}`
        }
        const [ source, copy ] = [ await cmOf(0), await cmOf(1) ]
        const text = async (part: string): Promise<string> => await ((await partsOf(deck)).file(part) as JSZip.JSZipObject).async("string")
        const sourceXml = await text(source)
        await rewrite(deck, copy, () => sourceXml)
        /*  and the source's creation id  */
        const slides = (await stateOf(deck)).slides
        const creation = async (index: number): Promise<string> =>
            /<p14:creationId [^>]*val="(\d+)"/.exec(await text((await stateOf(deck)).slides[index]?.part as string))?.[1] ?? ""
        const sourceId = await creation(0)
        await rewrite(deck, slides[1]?.part as string, (xml) => xml.replace(/(<p14:creationId [^>]*val=")\d+"/, `$1${sourceId}"`))
        const ids = [ ...sourceXml.matchAll(/<p188:(?:cm|reply) id="(\{[^}]+\})"/g) ].map((m) => m[1] as string)
        expect(await verifyFile(deck)).toEqual(ids.map((id) => `${copy}: comment id ${id} is used twice`))

        /*  an apply on another slide repairs it: W_REPAIRED naming the
            rule, no W_INPUT_DEFECT; the source keeps its GUIDs, the
            copy's reply stays in its comment  */
        const warnings = (await executeOps(deck, { ops: [ { op: "slide.fill", slide: "2", notes: "Notiz" } ] } as never, OPTS)).warnings
        expect(warnings.map((w) => w.code)).toEqual([ "W_REPAIRED" ])
        expect(warnings[0]?.message).toMatch(new RegExp(`${copy} \\(comment-id: comment ids .* are used on an earlier slide too\\); pptc gave `
            + "them fresh GUIDs, a reply's link to its comment along, its slide a creation id of its own, and the comments' slide monikers"))
        expect(await verifyFile(deck)).toEqual([])
        expect(await text(source)).toBe(sourceXml)
        const renewed = await text(copy)
        expect(ids.filter((id) => renewed.includes(id))).toEqual([])
        const plain = (xml: string): string => xml.replace(/\{[0-9A-F-]{36}\}/g, "{}").replace(/<pc:sldMk [^>]*\/>/g, "<pc:sldMk/>")
        expect(plain(renewed)).toBe(plain(sourceXml))
        /*  the copy's own creation id, its comments' monikers naming it  */
        const copyId = await creation(1)
        expect(copyId).not.toBe(sourceId)
        expect([ ...renewed.matchAll(/<pc:sldMk ([^>]*)\/>/g) ].map((m) => m[1])).toEqual([ `cId="${copyId}" sldId="${slides[1]?.id ?? 0}"` ])
        expect((await stateOf(deck)).slides[1]?.comments?.map((c) => [ c.text, ...(c.replies ?? []).map((r) => r.text) ]))
            .toEqual([ [ "eins", "zwei" ] ])

        /*  on the slide itself, with a reply the op adds: the guard
            compares its comments by their places  */
        await rewrite(deck, copy, () => sourceXml)
        const again = await apply(deck, [ { op: "comment.add", slide: "1", author: "A B", text: "drei", replyTo: 0 },
            { op: "slide.fill", slide: "1", notes: "Kopie" } ]) as { code: string }[]
        expect(again.map((w) => w.code)).toEqual([ "W_REPAIRED" ])
        expect(await verifyFile(deck)).toEqual([])
        expect((await stateOf(deck)).slides[1]?.comments?.map((c) => [ c.text, ...(c.replies ?? []).map((r) => r.text) ]))
            .toEqual([ [ "eins", "zwei", "drei" ] ])
        const second = await text(copy)
        expect(ids.filter((id) => second.includes(id))).toEqual([])
    })

    it("the content guard lets exactly the ids a repair renewed change, every other comment keeps its id", async () => {
        const deck = await freshDeck("comments-renewed-guard.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "comment.add", slide: "0", author: "A B", text: "eins" },
            { op: "comment.add", slide: "0", author: "C D", text: "zwei", replyTo: 0 } ])
        await apply(deck, [ { op: "slide.copy", slide: "0" } ])
        await apply(deck, [ { op: "comment.add", slide: "1", author: "A B", text: "drei" } ])
        const [ source, copy ] = ((await stateOf(deck)).slides.map((s) => s.part))
        const cmOf = async (zip: JSZip, part: string): Promise<string> => {
            const rels = await (zip.file(part.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels")) as JSZip.JSZipObject).async("string")
            return `ppt/comments/${/Target="\.\.\/comments\/([^"]+)"/.exec(rels)?.[1] ?? ""}`
        }
        const idsOf = (xml: string): string[] => [ ...xml.matchAll(/<p188:(?:cm|reply) id="(\{[^}]+\})"/g) ].map((m) => m[1] as string)
        /*  as pptc 1.2 left it: the copied comment and its reply with the
            source's GUIDs, the comment added later with one of its own  */
        const zip = await partsOf(deck)
        const [ sourceCm, copyCm ] = [ await cmOf(zip, source as string), await cmOf(zip, copy as string) ]
        const dups = idsOf(await (zip.file(sourceCm) as JSZip.JSZipObject).async("string"))
        let xml = await (zip.file(copyCm) as JSZip.JSZipObject).async("string")
        const [ cm, reply, own ] = idsOf(xml) as [ string, string, string ]
        xml = xml.split(cm).join(dups[0] as string).split(reply).join(dups[1] as string)
        zip.file(copyCm, xml)
        const before = await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" }))
        const out = async (edit: (x: string) => string): Promise<JSZip> => {
            const z = await JSZip.loadAsync(await before.generateAsync({ type: "nodebuffer" }))
            z.file(copyCm, edit(xml))
            return await JSZip.loadAsync(await z.generateAsync({ type: "nodebuffer" }))
        }
        const fresh = (x: string): string => x.split(dups[0] as string).join("{00000000-0000-0000-0000-00000000000A}")
            .split(dups[1] as string).join("{00000000-0000-0000-0000-00000000000B}")
        const expects: Parameters<typeof verifyContent>[2] = [ { source: source as string, label: "#0", notes: false, assets: "same" },
            { source: copy as string, label: "#1", notes: false, assets: "same", comments: 0, commentsRenewed: dups } ]
        /*  the renewed ones fresh: fine; the comment of its own changed
            its id, or a renewed one its text: caught  */
        expect((await verifyContent(before, await out(fresh), expects)).blocked).toEqual([])
        expect((await verifyContent(before, await out((x) => fresh(x).split(own).join("{00000000-0000-0000-0000-00000000000C}")), expects))
            .blocked.join(" ")).toMatch(/the comment 1 would change or go/)
        expect((await verifyContent(before, await out((x) => fresh(x).replace(">zwei<", ">vier<")), expects)).blocked.join(" "))
            .toMatch(/the reply 0\.0 would change or go/)
    })

    it("the content guard checks the comments of a slide copy by their places, with ids of their own", async () => {
        const deck = await freshDeck("comments-copy-guard.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "comment.add", slide: "0", author: "A B", text: "eins" },
            { op: "comment.add", slide: "0", author: "C D", text: "zwei", replyTo: 0 } ])
        const source = (await stateOf(deck)).slides[0]?.part as string
        const before = await partsOf(deck)
        await apply(deck, [ { op: "slide.copy", slide: "0" } ])
        const copy = (await stateOf(deck)).slides[1]?.part as string
        const out = await partsOf(deck)
        const rels = await (out.file(copy.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels")) as JSZip.JSZipObject).async("string")
        const cmPart = `ppt/comments/${/Target="\.\.\/comments\/([^"]+)"/.exec(rels)?.[1] ?? ""}`
        const xml = await (out.file(cmPart) as JSZip.JSZipObject).async("string")
        const changed = async (edit: (x: string) => string): Promise<JSZip> => {
            const zip = await partsOf(deck)
            zip.file(cmPart, edit(xml))
            return await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" }))
        }
        const expects: Parameters<typeof verifyContent>[2] = [ { source, label: "#0", notes: false, assets: "same" },
            { source, label: "#1", notes: false, assets: "same", comments: 0 } ]
        expect((await verifyContent(before, out, expects)).blocked).toEqual([])
        expect((await verifyContent(before, await changed((x) => x.replace(/id="\{[^}]+\}"/g, (m) => m.replace(/[0-9A-F]/g, "A"))),
            expects)).blocked).toEqual([])
        expect((await verifyContent(before, await changed((x) => x.replace(">zwei<", ">drei<")), expects)).blocked.join(" "))
            .toMatch(/the reply 0\.0 would change or go/)
        expect((await verifyContent(before, await changed((x) => x.replace(/<p188:replyLst>.*<\/p188:replyLst>/s, "")), expects))
            .blocked.join(" ")).toMatch(/the reply 0\.0 would change or go/)
    })

    it("the content guard lets exactly the planned comments come and keeps the others", async () => {
        const deck = await freshDeck("comments-guard.pptx")
        await apply(deck, [ { op: "slide.add", layout: "DEFAULT" }, { op: "comment.add", slide: "0", author: "A B", text: "eins" } ])
        const part = (await stateOf(deck)).slides[0]?.part as string
        const before = await partsOf(deck)
        const cmPart = Object.keys(before.files).find((f) => f.startsWith("ppt/comments/") && !f.endsWith("/")) as string
        const xml = await (before.file(cmPart) as JSZip.JSZipObject).async("string")
        const changed = async (edit: (x: string) => string): Promise<JSZip> => {
            const zip = await partsOf(deck)
            zip.file(cmPart, edit(xml))
            return await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" }))
        }
        const expect1 = (comments?: number): Parameters<typeof verifyContent>[2] =>
            [ { source: part, label: "#0", notes: false, assets: "same", ...comments !== undefined && { comments } } ]
        const added = await changed((x) => x.replace("</p188:cmLst>", `${/<p188:cm .*<\/p188:cm>/s.exec(x)?.[0]
            .replace(/id="\{[^}]+\}"/, "id=\"{00000000-0000-0000-0000-000000000001}\"") ?? ""}</p188:cmLst>`))
        expect((await verifyContent(before, added, expect1(1))).blocked).toEqual([])
        expect((await verifyContent(before, added, expect1(2))).blocked.join(" ")).toMatch(/1 review comment\(s\) or replies would come, the ops add 2/)
        expect((await verifyContent(before, added, expect1())).blocked.join(" ")).toMatch(/would change/)
        const edited = await changed((x) => x.replace("eins", "zwei"))
        expect((await verifyContent(before, edited, expect1(0))).blocked.join(" ")).toMatch(/comment \{.*\} would change or go/)
    })
})
