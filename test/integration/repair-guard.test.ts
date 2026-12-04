/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: the engine's repairs relax exactly the content guard's
**  checks they may affect, end to end -- an input defect repaired on a
**  touched slide reports W_REPAIRED and its expectation lets the
**  slide's animations (a dead animation target, a dead relationship) or
**  transition (a dead relationship) change; a slide without a repair
**  keeps both checks, and the guard catches an effect gone there.
*/

import { describe, expect, it, vi } from "vitest"
import { mkdirSync, readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import JSZip from "jszip"
import { buildEmptyDeck } from "../../src/engine/seed.js"
import { DeckArchive, readDeckState } from "../../src/engine/reader.js"
import { executeOps } from "../../src/commands/apply.js"
import { verifyContent, type SlideExpect } from "../../src/engine/guard.js"
import { OPTS, TMP } from "../util/elements.js"

/*  every call of the content guard the engine makes: its input, output
    and expectations  */
const calls = vi.hoisted(() => [] as { before: JSZip, after: JSZip, expects: SlideExpect[] }[])
vi.mock("../../src/engine/guard.js", async (importOriginal) => {
    const mod = await importOriginal<typeof import("../../src/engine/guard.js")>()
    return {
        ...mod,
        verifyContent: async (...args: Parameters<typeof mod.verifyContent>) => {
            calls.push({ before: args[0], after: args[1], expects: args[2] })
            return await mod.verifyContent(...args)
        }
    }
})
const FIXTURE = path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "fixtures", "neutral-template.pptx")

/**  a main sequence of click effects (appear) on the given shape ids  */
const timing = (spids: string[]): string => "<p:timing><p:tnLst><p:par><p:cTn id=\"1\" dur=\"indefinite\" restart=\"never\" nodeType=\"tmRoot\">"
    + "<p:childTnLst><p:seq concurrent=\"1\" nextAc=\"seek\"><p:cTn id=\"2\" dur=\"indefinite\" nodeType=\"mainSeq\"><p:childTnLst>"
    + spids.map((spid, k) => {
        const id = 3 + k * 4
        return `<p:par><p:cTn id="${id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>`
            + `<p:par><p:cTn id="${id + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>`
            + `<p:par><p:cTn id="${id + 2}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">`
            + "<p:stCondLst><p:cond delay=\"0\"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr>"
            + `<p:cTn id="${id + 3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>`
            + `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>`
            + "</p:cBhvr><p:to><p:strVal val=\"visible\"/></p:to></p:set></p:childTnLst></p:cTn></p:par>"
            + "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"
    }).join("")
    + "</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"

/**  the text of a part  */
const text = async (zip: JSZip, part: string): Promise<string> => await (zip.file(part) as JSZip.JSZipObject).async("string")

describe("repairs and the content guard", () => {
    it("relaxes the checks a repair may affect on its slide only, the guard catching an effect gone elsewhere", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "repair-guard.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        await executeOps(deck, { ops: [ "A", "B", "C" ].map((t) =>
            ({ op: "slide.add", layout: "CONTENT", placeholders: { title: { text: t } } })) } as never, OPTS)
        const slides = (await readDeckState(await DeckArchive.open(deck))).slides
        const title = (i: number): string => String(slides[i]?.shapes.find((s) => s.name === "PptcPh-0")?.id ?? "")

        /*  A: an effect on its title and one on a missing shape; B: an
            effect on its title and a relationship to a missing part; C:
            an effect on its title  */
        const zip = await JSZip.loadAsync(readFileSync(deck))
        const [ a, b, c ] = slides.map((s) => s.part) as [ string, string, string ]
        const withTiming = async (part: string, spids: string[]): Promise<void> =>
            void zip.file(part, (await text(zip, part)).replace("</p:clrMapOvr>", `</p:clrMapOvr>${timing(spids)}`))
        await withTiming(a, [ title(0), "999" ])
        await withTiming(b, [ title(1) ])
        await withTiming(c, [ title(2) ])
        const rels = b.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels")
        zip.file(rels, (await text(zip, rels)).replace("</Relationships>",
            "<Relationship Id=\"rIdGone\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" "
            + "Target=\"../media/gone.png\"/></Relationships>"))
        writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))

        calls.length = 0
        const res = await executeOps(deck, { ops: [ 0, 1, 2 ].map((i) =>
            ({ op: "slide.fill", slide: String(i), placeholders: { title: { text: `T${i}` } } })) } as never, OPTS)
        const repaired = res.warnings.filter((w) => w.code === "W_REPAIRED")
        expect(repaired.map((w) => w.slide?.index)).toEqual([ 0, 1 ])
        expect(repaired.map((w) => w.message)).toEqual([ expect.stringMatching(/animation targets missing shape id 999\); pptc removed/),
            expect.stringMatching(/dead relationship target ppt\/media\/gone\.png\); pptc dropped relationships rIdGone/) ])

        /*  the expectations: A's animations, B's animations and
            transition may change; C keeps both  */
        expect(calls).toHaveLength(1)
        const { before, after, expects } = calls[0] as { before: JSZip, after: JSZip, expects: SlideExpect[] }
        expect(expects.map((e) => [ e.timingRepaired, e.transition ])).toEqual([ [ true, false ], [ true, true ], [ false, false ] ])
        expect((await verifyContent(before, after, expects)).blocked).toEqual([])

        /*  an effect gone from the output: allowed on A (its repair), the
            guard's finding on C  */
        const gone = async (part: string): Promise<JSZip> => {
            const out = await JSZip.loadAsync(await after.generateAsync({ type: "nodebuffer" }))
            out.file(part, (await text(out, part)).replace(/<p:timing>.*<\/p:timing>/s, ""))
            return await JSZip.loadAsync(await out.generateAsync({ type: "nodebuffer" }))
        }
        const check = async (out: JSZip): Promise<string> => {
            const found = await verifyContent(before, out, expects)
            return [ ...found.blocked, ...found.lost.map((l) => l.what) ].join(" ")
        }
        expect(await check(await gone(a))).toBe("")
        expect(await check(await gone(c))).toMatch(/slide #2 'T2': an animation effect of the main sequence would change or go/)
        /*  B's transition may change (its repair), C's may not  */
        const transition = async (part: string): Promise<JSZip> => {
            const out = await JSZip.loadAsync(await after.generateAsync({ type: "nodebuffer" }))
            out.file(part, (await text(out, part)).replace("<p:timing>", "<p:transition spd=\"slow\"><p:fade/></p:transition><p:timing>"))
            return await JSZip.loadAsync(await out.generateAsync({ type: "nodebuffer" }))
        }
        expect(await check(await transition(b))).toBe("")
        expect(await check(await transition(c))).toMatch(/slide #2 'T2': .*transition/)
    })
})
