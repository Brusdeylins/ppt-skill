/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: anim.explain. The steps expand into the effects anim.set
**  writes -- one click group per step, its effects in parallel, `wait` an
**  automatic advance -- and `state --level full` reads them back as the
**  flat list; a colour highlight returns at the next step; moves draw
**  their paths from the slide (by offsets, to places, along straight and
**  elbow connectors, the element put on the connector's start); what the
**  steps say becomes the `[n]` paragraphs of the speaker notes, replaced
**  on a re-run, continued by `append`; a trigger's explainer numbers its
**  own; `append` starts from what the sequence leaves visible and moves
**  an element from where its motion paths left it; invalid
**  steps fail at plan time; W_ANIM_STATIC flags a hidden cover and a
**  move ending over text (a group's text by its elements'); el.rm,
**  slide.copy and slide.morph keep the explainer consistent (a Morph
**  copy without the notes of the timeline it drops). Explainers 2: a
**  packet sent along straight, elbow and curved connectors (its frame
**  stays, the path starts at the connector), the arrival as a ring (the
**  sequence's helper off the slide, reused, removed, guarded) or a pulse
**  of the element the end is glued to, the step's highlights on
**  arrival; dims and undims; show and hide items with effects of their
**  own; smooth and linear motion; moves along a curved connector.
*/

import { beforeEach, describe, expect, it } from "vitest"
import { readFileSync } from "node:fs"
import type { Document, Element } from "@xmldom/xmldom"
import JSZip from "jszip"
import { executeOps } from "../../src/commands/apply.js"
import { verifyContent } from "../../src/engine/guard.js"
import { PptcError } from "../../src/infra/errors.js"
import { verifyFile } from "../../src/engine/verify.js"
import { elements, firstElement, serializeElement } from "../../src/engine/xml.js"
import type { AnimStepInfo, FillInfo, SlideAnimations } from "../../src/core/model.js"
import { OPTS, apply, craftSlide, freshDeck, shapeNamed, slideDoc, stateOf } from "../util/elements.js"

let deck: string

/**  the animations of a slide as state reads them, the generated name
     suffixes left out  */
const animsOf = async (index: number): Promise<SlideAnimations> => {
    const anims = (await stateOf(deck)).slides[index]?.animations ?? { main: [], triggers: [] }
    return JSON.parse(JSON.stringify(anims).replace(/-[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}/g, "")) as SlideAnimations
}

/**  the effects of the main sequence in short: start, type:effect, target  */
const short = (steps: AnimStepInfo[]): string[] => steps.map((s) =>
    `${s.start} ${s.type}:${s.effect} ${typeof s.target === "string" ? s.target : JSON.stringify(s.target)}`)

/**  the notes of a slide  */
const notesOf = async (index: number): Promise<string | null> => (await stateOf(deck)).slides[index]?.notes ?? null

/**  the timing of a slide as text  */
const timingText = (doc: Document): string => {
    const t = elements(doc, "p:timing")[0]
    return t === undefined ? "" : serializeElement(t as Element)
}

/**  the error an apply fails with (code and message), null on success  */
const errorOf = async (ops: unknown[]): Promise<{ code: string, message: string } | null> => {
    try {
        await executeOps(deck, { ops } as never, OPTS)
        return null
    }
    catch (err) {
        if (err instanceof PptcError)
            return { code: err.code, message: err.message }
        throw err
    }
}

/**  the warnings of one code  */
const codes = (warnings: unknown[], code: string): { code: string, message: string }[] =>
    (warnings as { code: string, message: string }[]).filter((w) => w.code === code)

/**  the offset of a shape (inches)  */
const offOf = (doc: Document, name: string): { x: number, y: number } => {
    const off = firstElement(shapeNamed(doc, name), "a:off") as Element
    return { x: Number(off.getAttribute("x")) / 914400, y: Number(off.getAttribute("y")) / 914400 }
}

/**  a three-tier diagram: client, server and database boxes, a
     straight and an elbow connector, a token, an explanation text of
     three paragraphs and a button  */
beforeEach(async () => {
    deck = await freshDeck(`explain-${Math.random().toString(36).slice(2)}.pptx`)
    await apply(deck, [
        { op: "slide.add", layout: "Title Only", placeholders: { title: { text: "Ablauf" } }, notes: "Einleitung.", ref: "s" },
        { op: "el.add", slide: "$s", elements: [
            { type: "shape", shape: "rect", name: "Client", frame: { x: 1, y: 2, w: 2, h: 1 }, text: "Client", fill: "accent1" },
            { type: "shape", shape: "rect", name: "Server", frame: { x: 5, y: 2, w: 2, h: 1 }, text: "Server", fill: "4F81BD" },
            { type: "shape", shape: "rect", name: "DB", frame: { x: 9, y: 4, w: 2, h: 1 }, text: "DB" },
            { type: "connector", name: "Req", from: { el: "Client", side: "right" }, to: { el: "Server", side: "left" } },
            { type: "connector", name: "Query", from: { el: "Server", side: "right" }, to: { el: "DB", side: "top" }, route: "elbow" },
            { type: "connector", name: "Bogen", from: { el: "Client", side: "bottom" }, to: { el: "DB", side: "left" }, route: "curved" },
            { type: "shape", shape: "ellipse", name: "Token", frame: { x: 0.5, y: 6, w: 0.3, h: 0.3 }, fill: "accent2" },
            { type: "textbox", name: "Text", frame: { x: 1, y: 5, w: 5, h: 1.5 }, text: "eins\nzwei\ndrei" },
            { type: "shape", shape: "rect", name: "Knopf", frame: { x: 11.5, y: 6.5, w: 1, h: 0.5 }, text: "Los", fill: "accent3" }
        ] }
    ])
})

describe("anim.explain", () => {
    it("expands its steps into click groups and reads back as the flat list", async () => {
        const warnings = await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { show: [ "Server" ], say: "Der Server kommt." },
            { show: [ "Token", { el: "Text", paragraph: 0 } ], move: { el: "Token", along: "Req" }, highlight: { el: "Client" } },
            { move: { el: "Token", along: "Query" }, highlight: { el: "Server", style: "pulse" }, show: [ { el: "Text", paragraph: [ 1, 2 ] } ],
                wait: 1.5, say: "Weiter zur DB." },
            { hide: [ "Token" ], highlight: { el: "DB", style: "pulse" } }
        ] } ])
        expect(codes(warnings, "W_ANIM_STATIC")).toEqual([])
        const anims = await animsOf(0)
        expect(short(anims.main)).toEqual([
            "click entrance:fade Server",
            "click entrance:fade Token",
            "with entrance:fade {\"el\":\"Text\",\"paragraph\":0}",
            "with emphasis:changeFillColor Client",
            "with path:lineRight Token",
            "after entrance:fade {\"el\":\"Text\",\"paragraph\":[1,2]}",
            "with emphasis:flashBulb Server",
            "with path:lineRight Token",
            "with emphasis:changeFillColor Client",
            "click exit:fade Token",
            "with emphasis:flashBulb DB"
        ])
        /*  a waited step: every effect 1.5 s after the previous step; the
            highlight colour (accent2) and its way back (the client's own
            fill as the slide gives it: accent1)  */
        expect(anims.main.slice(5, 9).map((s) => s.delay)).toEqual([ 1.5, 1.5, 1.5, 1.5 ])
        expect(anims.main[3]).toMatchObject({ duration: 0.5 })
        expect(anims.main[3]?.color).toBeUndefined()
        expect(anims.main[8]).toMatchObject({ color: "accent1", duration: 0.5 })
        expect(anims.main[0]).toMatchObject({ duration: 0.5 })
        expect(anims.main[4]).toMatchObject({ duration: 1 })
        expect(await notesOf(0)).toBe("Einleitung.\n[1] Der Server kommt.\n[3] Weiter zur DB.")
        expect(await verifyFile(deck)).toEqual([])
    })

    it("chains waited steps one after the other (time groups start at the end of the previous one)", async () => {
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { show: [ "Server" ], wait: 0.5 }, { show: [ "DB" ], wait: 1 }, { highlight: { el: "Client" }, move: { el: "Token", to: { dx: 1 } },
                wait: 0 } ] } ])
        /*  one click group starting with the slide; its time groups at
            0, 1 s (0.5 s wait + 0.5 s fade), 2.5 s (+ 1 s wait + 0.5 s)  */
        const clicks = elements(await slideDoc(deck, 0), "p:par").filter((p) => p.parentNode?.parentNode?.parentNode?.nodeName === "p:seq")
        expect(clicks).toHaveLength(1)
        const groups = elements(clicks[0] as Element, "p:par").filter((p) => p.parentNode?.parentNode === firstElement(clicks[0] as Element, "p:cTn"))
        expect(groups.map((g) => firstElement(g, "p:cond")?.getAttribute("delay"))).toEqual([ "0", "1000", "2500" ])
    })

    it("puts the token on the connector's start and draws its paths along straight and elbow connectors", async () => {
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { move: { el: "Token", along: "Req" } },
            { move: { el: "Token", along: "Query" } },
            { move: { el: "Token", along: "Query", reverse: true } },
            { move: { el: "Token", to: { dx: -1, dy: 0.75 } } },
            { move: { el: "Token", to: { x: 0.35 } } }
        ] } ])
        /*  the token's centre on Req's start: the client's right side
            (3, 2.5)  */
        expect(offOf(await slideDoc(deck, 0), "Token")).toEqual({ x: 2.85, y: 2.35 })
        /*  the fixture's slide: 12191695 x 6858000 EMU  */
        const w = 12191695 / 914400
        const h = 7.5
        const f = (v: number, of: number): number => Number((v / of).toFixed(5))
        const paths = (await animsOf(0)).main.map((s) => s.path)
        /*  along Req: 2 in to the right; on to Query's start (the
            server's right side, 7/2.5), along its elbow to the top of the
            DB (10/4): across, down; back the same way; by an offset; to
            x 0.35 (top-left: the centre's offset from 3/2.5 is -2.5)  */
        expect(paths).toEqual([
            `M 0 0 L ${f(2, w)} 0 E`,
            `M ${f(2, w)} 0 L ${f(4, w)} 0 L ${f(7, w)} 0 L ${f(7, w)} ${f(1.5, h)} E`,
            `M ${f(7, w)} ${f(1.5, h)} L ${f(7, w)} 0 L ${f(4, w)} 0 E`,
            `M ${f(4, w)} 0 L ${f(3, w)} ${f(0.75, h)} E`,
            `M ${f(3, w)} ${f(0.75, h)} L ${f(-2.5, w)} ${f(0.75, h)} E`
        ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("replaces its own timeline and notes paragraphs on a re-run, other paragraphs stay", async () => {
        const ops = [ { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { show: [ "Server" ], say: "Eins." }, { highlight: { el: "Server" }, say: "Zwei." } ] } ]
        await apply(deck, ops)
        const once = timingText(await slideDoc(deck, 0))
        await apply(deck, [ { op: "slide.fill", slide: "0", notes: "Einleitung.\n[1] Eins.\n[2] Zwei.\nNachwort." } ])
        await apply(deck, ops)
        expect(timingText(await slideDoc(deck, 0))).toBe(once)
        expect(await notesOf(0)).toBe("Einleitung.\n[1] Eins.\n[2] Zwei.\nNachwort.")
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "DB" ], say: "Neu." } ] } ])
        expect(await notesOf(0)).toBe("Einleitung.\n[1] Neu.\nNachwort.")
        expect(short((await animsOf(0)).main)).toEqual([ "click entrance:fade DB" ])
        /*  no say: the former paragraphs go, the notes keep the rest  */
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "DB" ] } ] } ])
        expect(await notesOf(0)).toBe("Einleitung.\nNachwort.")
    })

    it("appends to a timeline it finds, its notes numbered on", async () => {
        await apply(deck, [ { op: "anim.add", slide: "0", target: "Client", type: "entrance", effect: "fly", dir: "left" } ])
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "append", steps: [ { show: [ "Server" ], say: "A." } ] } ])
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "append", steps: [ { show: [ "DB" ], say: "B." } ] } ])
        expect(short((await animsOf(0)).main)).toEqual([ "click entrance:fly Client", "click entrance:fade Server", "click entrance:fade DB" ])
        expect(await notesOf(0)).toBe("Einleitung.\n[1] A.\n[2] B.")
    })

    it("builds the sequence a click on an element starts, with notes of its own", async () => {
        await apply(deck, [
            { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "Server" ], say: "Haupt." } ] },
            { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [
                { show: [ "DB" ], say: "Klick eins." }, { highlight: { el: "DB", style: "pulse" }, say: "Klick zwei." } ] }
        ])
        const anims = await animsOf(0)
        expect(short(anims.main)).toEqual([ "click entrance:fade Server" ])
        expect(anims.triggers.map((t) => [ t.click, short(t.steps) ]))
            .toEqual([ [ "Knopf", [ "click entrance:fade DB", "click emphasis:flashBulb DB" ] ] ])
        expect(await notesOf(0)).toBe("Einleitung.\n[1] Haupt.\n[Knopf 1] Klick eins.\n[Knopf 2] Klick zwei.")
        await apply(deck, [ { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [
            { show: [ "DB" ], say: "Nur noch." } ] } ])
        expect(await notesOf(0)).toBe("Einleitung.\n[1] Haupt.\n[Knopf 1] Nur noch.")
        expect(short((await animsOf(0)).main)).toEqual([ "click entrance:fade Server" ])
    })

    it("fails at plan time on unknown names and invalid steps", async () => {
        const fail = async (steps: unknown[], defaults?: unknown): Promise<{ code: string, message: string } | null> =>
            await errorOf([ { op: "anim.explain", slide: "0", mode: "replace", steps, ...defaults !== undefined && { defaults } } ])
        expect(await fail([ { show: [ "Nichts" ] } ])).toMatchObject({ code: "E_ADDR_NOTFOUND", message: expect.stringContaining("steps[0]") })
        expect(await fail([ { move: { el: "Token", along: "Nichts" } } ])).toMatchObject({ code: "E_ADDR_NOTFOUND" })
        expect(await fail([ { show: [ "Server" ] }, { show: [ "Server" ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringMatching(/steps\[1\]: 'Server-[^']*' is visible/) })
        expect(await fail([ { hide: [ "Server" ] }, { hide: [ "Server" ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("is hidden at this step") })
        expect(await fail([ { highlight: { el: "Server" } }, { show: [ "Server" ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringMatching(/steps\[0\]: 'Server-[^']*' is hidden/) })
        expect(await fail([ { show: [ "Token" ], hide: [ "Token" ] } ])).toMatchObject({ code: "E_SCHEMA" })
        expect(await fail([ { show: [ "Text" ] }, { show: [ { el: "Text", paragraph: 1 } ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("as a whole and by paragraph") })
        expect(await fail([ { show: [ { el: "Text", paragraph: 5 } ] } ])).toMatchObject({ code: "E_SCHEMA" })
        expect(await fail([ { highlight: { el: "DB" } } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("solid fill") })
        expect(await fail([ { move: { el: "Token", along: "Client" } } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("is no connector") })
        expect(await fail([ { move: { el: "Req", to: { dx: 1 } } } ])).toMatchObject({ code: "E_SCHEMA" })
        /*  the title placeholder takes its frame from the layout  */
        expect(await fail([ { move: { el: "PptcPh-0", to: { dx: 1 } } } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("takes its frame from the layout") })
        expect(await fail([ { move: { el: "Token", along: "Req" } }, { move: { el: "PptcPh-0", along: "Req" } } ])).toMatchObject({ code: "E_SCHEMA" })
        expect(await fail([ { show: [ "Server" ] } ], { show: { effect: "nope" } }))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringMatching(/defaults\.show: unknown entrance effect 'nope' -- valid: .*fade/) })
        expect(await fail([ { show: [ "Server" ] } ], { hide: { effect: "fade", dir: "left" } }))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("takes no 'dir'") })
        expect(await fail([ { say: "nur reden" } ])).toMatchObject({ code: "E_SCHEMA" })
        expect(await fail([ { show: [ "Server" ], say: "zwei\nZeilen" } ])).toMatchObject({ code: "E_SCHEMA" })
        expect(await fail([ { highlight: { el: "Server", style: "pulse", color: "accent1" } } ])).toMatchObject({ code: "E_SCHEMA" })
    })

    it("takes other effects and durations as defaults", async () => {
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace",
            defaults: { show: { effect: "wipe", dir: "left", duration: 1 }, hide: { effect: "zoom" }, move: { duration: 2 },
                highlight: { color: "C00000", duration: 0.25 } },
            steps: [ { show: [ "Server" ], highlight: { el: "Client" } }, { hide: [ "Server" ], move: { el: "Token", to: { dy: -1 } } } ] } ])
        const main = (await animsOf(0)).main
        expect(main.map((s) => [ s.effect, s.dir ?? "", s.duration ?? 0, s.color ?? "" ])).toEqual([
            [ "wipe", "left", 1, "" ], [ "changeFillColor", "", 0.25, "C00000" ], [ "zoom", "in", 0.5, "" ], [ "lineRight", "", 2, "" ],
            [ "changeFillColor", "", 0.25, "accent1" ]
        ])
    })

    it("warns when a hidden element covers text or a move ends over text (W_ANIM_STATIC)", async () => {
        const warnings = await apply(deck, [
            { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "Deckel", frame: { x: 5.2, y: 2.2, w: 1.5, h: 0.6 },
                fill: "accent4" }, { type: "shape", shape: "ellipse", name: "Marke", frame: { x: 12, y: 1, w: 0.4, h: 0.4 }, fill: "accent2" } ] },
            { op: "anim.explain", slide: "0", mode: "replace", steps: [
                { hide: [ "Deckel" ] }, { move: [ { el: "Marke", to: { x: 1.3, y: 5.2 } }, { el: "Token", to: { x: 1.5, y: 5.2 } } ] },
                { move: { el: "Marke", to: { dx: 0.2 } } } ] }
        ])
        /*  the token lies below the text: the text stays on top; the mark
            ends over its first line ("eins")  */
        expect(codes(warnings, "W_ANIM_STATIC").map((w) => w.message)).toEqual([
            expect.stringContaining("'Deckel' leaves"), expect.stringMatching(/'Marke' ends its moves over the text of 'Text-/) ])
    })

    it("returns a highlighted element to its own fill as the slide gives it: a theme colour with its modifiers", async () => {
        /*  the client darker 25% (a theme colour variant), the server in
            a hex colour  */
        expect(serializeElement(firstElement(shapeNamed(await slideDoc(deck, 0), "Client"), "a:solidFill") as Element))
            .toContain("<a:schemeClr val=\"accent1\"")
        await craftSlide(deck, 0, (xml) => {
            const plain = "<a:schemeClr val=\"accent1\"/>"
            const at = xml.indexOf(plain, xml.indexOf("name=\"Client-"))
            return `${xml.slice(0, at)}<a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>${xml.slice(at + plain.length)}`
        })
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { highlight: [ { el: "Client" }, { el: "Server" } ] }, { show: [ "Token" ] } ] } ])
        const resets = elements(await slideDoc(deck, 0), "p:animClr").slice(2)
            .map((clr) => serializeElement(firstElement(clr, "p:to") as Element).replace(/ xmlns:\w+="[^"]*"/g, ""))
        expect(resets).toEqual([ "<p:to><a:schemeClr val=\"accent1\"><a:lumMod val=\"75000\"/></a:schemeClr></p:to>",
            "<p:to><a:srgbClr val=\"4F81BD\"/></p:to>" ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("warns when a move along a connector ends over text, at apply time (W_ANIM_STATIC, --strict fails)", async () => {
        /*  a pointer from the client into the first line of the text  */
        const marker = { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "ellipse", name: "Marke", frame: { x: 12, y: 1, w: 0.4, h: 0.4 },
            fill: "accent2" }, { type: "connector", name: "Zeiger", from: { el: "Client", side: "bottom" }, to: [ 1.4, 5.2 ] } ] }
        const steps = [ { move: { el: "Marke", along: "Req" } }, { move: { el: "Marke", along: "Zeiger" } } ]
        await apply(deck, [ marker ])
        const before = readFileSync(deck)
        /*  on --dry-run the engine does not run: no finding yet  */
        const explain = { op: "anim.explain", slide: "0", mode: "replace", steps }
        expect(codes((await executeOps(deck, { ops: [ explain ] } as never, { ...OPTS, dryRun: true })).warnings, "W_ANIM_STATIC")).toEqual([])
        await expect(executeOps(deck, { ops: [ explain ] } as never, { ...OPTS, strict: true })).rejects.toMatchObject({ code: "E_LINT" })
        expect(readFileSync(deck).equals(before)).toBe(true)
        /*  along Zeiger it ends over the text's first line  */
        expect(codes(await apply(deck, [ explain ]), "W_ANIM_STATIC").map((w) => w.message))
            .toEqual([ expect.stringMatching(/'Marke-[^']*' ends its moves over the text of 'Text-/) ])
        /*  one ending beside the text: none  */
        expect(codes(await apply(deck, [ { ...explain, steps: [ ...steps, { move: { el: "Marke", to: { dx: 2 } } } ] } ]), "W_ANIM_STATIC"))
            .toEqual([])
    })

    it("lets a move along a connector end on a box's edge or leave the end picture (no W_ANIM_STATIC)", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "ellipse", name: "Marke",
            frame: { x: 12, y: 1, w: 0.4, h: 0.4 }, fill: "accent2" }, { type: "connector", name: "Zeiger", from: { el: "Client", side: "bottom" },
            to: [ 1.4, 5.2 ] } ] } ])
        /*  the headline case: along Req to the server's edge -- over its
            frame, beside its text --, along Query to the top of the DB  */
        const strict = async (steps: unknown[]): Promise<unknown[]> =>
            (await executeOps(deck, { ops: [ { op: "anim.explain", slide: "0", mode: "replace", steps } ] } as never, { ...OPTS, strict: true }))
                .warnings as unknown[]
        expect(codes(await strict([ { show: [ "Token" ], move: { el: "Token", along: "Req" } } ]), "W_ANIM_STATIC")).toEqual([])
        expect(codes(await strict([ { move: { el: "Marke", along: "Req" } }, { move: { el: "Marke", along: "Query" } } ]), "W_ANIM_STATIC"))
            .toEqual([])
        /*  over the text, but hidden afterwards: not in the end picture  */
        expect(codes(await strict([ { move: { el: "Marke", along: "Zeiger" } }, { hide: [ "Marke" ] } ]), "W_ANIM_STATIC")).toEqual([])
        /*  so a move to a place: over the text and hidden, or ending on
            the server's frame beside its text  */
        expect(codes(await strict([ { move: { el: "Marke", to: { x: 1.2, y: 5 } } }, { hide: [ "Marke" ] } ]), "W_ANIM_STATIC")).toEqual([])
        expect(codes(await strict([ { move: { el: "Marke", to: { x: 4.8, y: 2.3 } } } ]), "W_ANIM_STATIC")).toEqual([])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("keeps the explainer consistent through el.rm, slide.copy and slide.morph", async () => {
        const steps = [ { show: [ "Token" ], move: { el: "Token", along: "Req" } }, { highlight: { el: "Server" } } ]
        expect(await errorOf([ { op: "anim.explain", slide: "0", mode: "replace", steps }, { op: "el.rm", slide: "0", name: "Req" } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringMatching(/guides the move of 'Token-/) })
        await apply(deck, [
            { op: "anim.explain", slide: "0", mode: "replace", steps },
            { op: "el.rm", slide: "0", name: "Token" },
            { op: "slide.copy", slide: "0" },
            { op: "slide.morph", from: "0", changes: [ { op: "el.set", name: "Server", frame: { y: 3 } } ] }
        ])
        expect(short((await animsOf(0)).main)).toEqual([ "click emphasis:changeFillColor Server" ])
        expect(short((await animsOf(1)).main)).toEqual([])
        expect(short((await animsOf(2)).main)).toEqual([ "click emphasis:changeFillColor Server" ])
        expect(await verifyFile(deck)).toEqual([])
        /*  a later document removes the connector: the path is written  */
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { move: { el: "Server", along: "Req" } } ] } ])
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Req" } ])
        expect(short((await animsOf(0)).main)).toEqual([ "click path:lineRight Server" ])
    })

    it("takes the end picture of a move along a connector from its own sequence: another sequence's exit does not hide it", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "ellipse", name: "Marke",
            frame: { x: 12, y: 1, w: 0.4, h: 0.4 }, fill: "accent2" }, { type: "connector", name: "Zeiger", from: { el: "Client", side: "bottom" },
            to: [ 1.4, 5.2 ] } ] } ])
        const over = /'Marke-[^']*' ends its moves over the text of 'Text-/
        /*  the main sequence leaves the marker over the text; a button's
            sequence hides it -- but the button may never be clicked  */
        expect(codes(await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { move: { el: "Marke", along: "Zeiger" } } ] },
            { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [ { hide: [ "Marke" ] } ] } ]), "W_ANIM_STATIC")
            .map((w) => w.message)).toEqual([ expect.stringMatching(over) ])
        /*  a button's sequence moving it over the text and hiding it at its
            end: not in that sequence's end picture, whatever the main
            sequence does with it afterwards  */
        expect(codes(await apply(deck, [ { op: "anim.clear", slide: "0" },
            { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [ { move: { el: "Marke", along: "Zeiger" } },
                { hide: [ "Marke" ] } ] },
            { op: "anim.explain", slide: "0", mode: "replace", steps: [ { highlight: { el: "Marke", style: "pulse" } } ] } ]), "W_ANIM_STATIC"))
            .toEqual([])
        /*  the main sequence hides it at its end: no warning  */
        expect(codes(await apply(deck, [ { op: "anim.clear", slide: "0" }, { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { move: { el: "Marke", along: "Zeiger" } }, { hide: [ "Marke" ] } ] } ]), "W_ANIM_STATIC")).toEqual([])
    })

    it("takes no end picture of a move along a connector a later op of the document removed (no W_ANIM_STATIC)", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "ellipse", name: "Marke",
            frame: { x: 12, y: 1, w: 0.4, h: 0.4 }, fill: "accent2" }, { type: "connector", name: "Zeiger", from: { el: "Client", side: "bottom" },
            to: [ 1.4, 5.2 ] } ] } ])
        const strict = async (ops: unknown[]): Promise<unknown[]> =>
            (await executeOps(deck, { ops } as never, { ...OPTS, strict: true })).warnings as unknown[]

        /*  along Zeiger it ends over the text -- the slide's animations,
            the marker's, the main sequence's or the button's sequence
            (its button removed) go afterwards: nothing is left to end
            there  */
        const over = (on?: unknown): unknown => ({ op: "anim.explain", slide: "0", mode: "replace", ...on !== undefined && { on },
            steps: [ { move: { el: "Marke", along: "Req" } }, { move: { el: "Marke", along: "Zeiger" } } ] })
        expect(codes(await strict([ over(), { op: "anim.clear", slide: "0" } ]), "W_ANIM_STATIC")).toEqual([])
        expect(codes(await strict([ over(), { op: "anim.clear", slide: "0", target: "Marke" } ]), "W_ANIM_STATIC")).toEqual([])
        expect(codes(await strict([ over(), { op: "anim.set", slide: "0", mode: "replace", steps: [] } ]), "W_ANIM_STATIC")).toEqual([])
        expect(codes(await strict([ over({ click: "Knopf" }), { op: "el.rm", slide: "0", name: "Knopf" } ]), "W_ANIM_STATIC")).toEqual([])
        expect(short((await animsOf(0)).main)).toEqual([])

        /*  a later move of the marker by an offset, ending beside the
            text: the planner's end picture, none  */
        expect(codes(await strict([ over(), { op: "anim.clear", slide: "0", target: "Marke" }, { op: "anim.explain", slide: "0",
            mode: "append", steps: [ { move: { el: "Marke", to: { dx: 2 } } } ] } ]), "W_ANIM_STATIC")).toEqual([])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("counts a group's text by its elements' texts: a token beside a grouped box's label covers nothing", async () => {
        await apply(deck, [ { op: "el.group", slide: "0", els: [ "Client", "Server" ], name: "System" } ])
        /*  the headline case on grouped boxes, run twice (--strict
            passes): the token lies on the client's edge after the first
            run, beside its text  */
        const explain = { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "Token" ], say: "Anfrage." },
            { move: { el: "Token", along: "Req" } }, { hide: [ "Token" ] } ] }
        expect(await apply(deck, [ explain ])).toEqual([])
        expect(await apply(deck, [ explain ])).toEqual([])
        /*  an element added between the grouped boxes covers no text  */
        expect(await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "Mitte",
            frame: { x: 3.5, y: 2.2, w: 1, h: 0.6 }, text: "M" } ] } ])).toEqual([])
        /*  over a grouped box's label: the group's text is covered  */
        expect(codes(await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "Deckel",
            frame: { x: 1.6, y: 2.3, w: 0.8, h: 0.4 }, text: "D" } ] } ]), "W_ELEMENT_OVERLAP").map((w) => w.message))
            .toEqual([ expect.stringContaining("covers 'System'") ])
        expect(codes(await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "Token" ] },
            { move: { el: "Token", to: { x: 5.85, y: 2.35 } } } ] } ]), "W_ANIM_STATIC").map((w) => w.message))
            .toEqual([ expect.stringMatching(/'Token-[^']*' ends its moves over the text of 'System'/) ])
    })

    it("appends to what the sequence leaves visible", async () => {
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { show: [ "Token", { el: "Text", paragraph: 1 } ] }, { move: { el: "Token", along: "Req" } }, { hide: [ "Token" ] } ] } ])
        const append = async (steps: unknown[]): Promise<{ code: string, message: string } | null> =>
            await errorOf([ { op: "anim.explain", slide: "0", mode: "append", steps } ])
        /*  the token left: it moves only when shown again  */
        expect(await append([ { move: { el: "Token", to: { dx: 1 } } } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringMatching(/steps\[0\]: 'Token-[^']*' is hidden at this step/) })
        expect(await append([ { highlight: { el: "Token", style: "pulse" } } ])).toMatchObject({ code: "E_SCHEMA" })
        expect(await append([ { hide: [ "Token" ] } ])).toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("is hidden") })
        /*  the paragraph came: it can go, not come again  */
        expect(await append([ { show: [ { el: "Text", paragraph: 1 } ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("paragraph 1 of 'Text-") })
        expect(await append([ { hide: [ { el: "Text", paragraph: 1 } ] } ])).toBeNull()
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "append", steps: [ { show: [ "Token" ] },
            { move: { el: "Token", to: { dx: 1 } } } ] } ])
        expect(short((await animsOf(0)).main).slice(-2)).toEqual([ "click entrance:fade Token", "click path:lineRight Token" ])
        /*  so within one document: the effects planned before count  */
        expect(await errorOf([ { op: "anim.add", slide: "0", target: "DB", type: "exit", effect: "fade" },
            { op: "anim.explain", slide: "0", mode: "append", steps: [ { highlight: { el: "DB", style: "pulse" } } ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringMatching(/'DB-[^']*' is hidden/) })
    })

    it("appends moves from where the sequence's motion paths left the element, its frame where it is", async () => {
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { move: { el: "Token", along: "Req" } }, { move: { el: "Token", along: "Query" } } ] } ])
        const w = 12191695 / 914400
        const h = 7.5
        const f = (v: number, of: number): number => Number((v / of).toFixed(5))
        const paths = async (): Promise<(string | undefined)[]> => (await animsOf(0)).main.map((s) => s.path)
        const before = await paths()
        /*  along after along: back from the DB, the token's frame stays
            on Req's start, the earlier paths play from there  */
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "append", steps: [
            { move: { el: "Token", along: "Query", reverse: true } } ] } ])
        expect(offOf(await slideDoc(deck, 0), "Token")).toEqual({ x: 2.85, y: 2.35 })
        expect(await paths()).toEqual([ ...before, `M ${f(7, w)} ${f(1.5, h)} L ${f(7, w)} 0 L ${f(4, w)} 0 E` ])
        /*  by an offset after the moves; along again: across to its start
            first; two appends in one document continue each other  */
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "append", steps: [ { move: { el: "Token", to: { dx: 1 } } } ] },
            { op: "anim.explain", slide: "0", mode: "append", steps: [ { move: { el: "Token", along: "Req" } } ] } ])
        expect(offOf(await slideDoc(deck, 0), "Token")).toEqual({ x: 2.85, y: 2.35 })
        expect((await paths()).slice(-2)).toEqual([ `M ${f(4, w)} 0 L ${f(5, w)} 0 E`, `M ${f(5, w)} 0 L 0 0 L ${f(2, w)} 0 E` ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("continues a sequence's moves of the same document, not another sequence's", async () => {
        await apply(deck, [
            { op: "anim.explain", slide: "0", mode: "replace", steps: [ { move: { el: "Token", to: { dx: 1 } } } ] },
            { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [ { move: { el: "Token", to: { dy: 2 } } } ] },
            { op: "anim.explain", slide: "0", mode: "append", steps: [ { move: { el: "Token", to: { dx: 1 } } } ] }
        ])
        const w = 12191695 / 914400
        const f = (v: number): number => Number((v / w).toFixed(5))
        const anims = await animsOf(0)
        expect(anims.main.map((s) => s.path)).toEqual([ `M 0 0 L ${f(1)} 0 E`, `M ${f(1)} 0 L ${f(2)} 0 E` ])
        expect(anims.triggers[0]?.steps.map((s) => s.path)).toEqual([ `M 0 0 L 0 ${Number((2 / 7.5).toFixed(5))} E` ])
    })

    it("crosses to a connector's start when another sequence already moves the element: its frame and their paths stay", async () => {
        const w = 12191695 / 914400
        const h = 7.5
        const f = (v: number, of: number): number => Number((v / of).toFixed(5))
        /*  the token's centre (0.65, 6.15) to Req's start (3, 2.5), along
            to its end (5, 2.5)  */
        const crossed = `M 0 0 L ${f(2.35, w)} ${f(-3.65, h)} L ${f(4.35, w)} ${f(-3.65, h)} E`
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { move: { el: "Token", to: { dx: 1 } } } ] } ])
        await apply(deck, [ { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [
            { move: { el: "Token", along: "Req" } } ] } ])
        expect(offOf(await slideDoc(deck, 0), "Token")).toEqual({ x: 0.5, y: 6 })
        let anims = await animsOf(0)
        expect(anims.main.map((s) => s.path)).toEqual([ `M 0 0 L ${f(1, w)} 0 E` ])
        expect(anims.triggers[0]?.steps.map((s) => s.path)).toEqual([ crossed ])
        /*  the other way round, in one document: the trigger moved it, the
            main sequence's first along crosses too  */
        await apply(deck, [ { op: "anim.clear", slide: "0" },
            { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [ { move: { el: "Token", to: { dy: -1 } } } ] },
            { op: "anim.explain", slide: "0", mode: "replace", steps: [ { move: { el: "Token", along: "Req" } } ] } ])
        expect(offOf(await slideDoc(deck, 0), "Token")).toEqual({ x: 0.5, y: 6 })
        anims = await animsOf(0)
        expect(anims.main.map((s) => s.path)).toEqual([ crossed ])
        expect(anims.triggers[0]?.steps.map((s) => s.path)).toEqual([ `M 0 0 L 0 ${f(-1, h)} E` ])
        /*  the sequence's own earlier moves do not count on a re-run: its
            first along puts the token on the start  */
        await apply(deck, [ { op: "anim.clear", slide: "0" } ])
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { move: { el: "Token", to: { dx: 1 } } } ] } ])
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { move: { el: "Token", along: "Req" } } ] } ])
        expect(offOf(await slideDoc(deck, 0), "Token")).toEqual({ x: 2.85, y: 2.35 })
        expect((await animsOf(0)).main.map((s) => s.path)).toEqual([ `M 0 0 L ${f(2, w)} 0 E` ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("appends moves after motion paths of other ops: a preset's own path, PowerPoint's lines and curves; a relative path fails", async () => {
        const append = [ { op: "anim.explain", slide: "0", mode: "append", steps: [ { move: { el: "Token", to: { dx: 0, dy: -1 } } } ] } ]
        await apply(deck, [ { op: "anim.add", slide: "0", target: "Token", type: "path", effect: "lineRight" }, ...append ])
        expect((await animsOf(0)).main.at(-1)?.path).toBe(`M 0.25 0 L 0.25 ${Number((-1 / 7.5).toFixed(5))} E`)
        /*  a path played back (rewind) leaves the element where it was  */
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "replace", steps: [
            { target: "Token", type: "path", effect: "lineRight", path: "M -4.16667E-6 -4.07407E-6 L 0.29236 0.00093 E" },
            { target: "Token", type: "path", effect: "lineRight", path: "M 0 0 L 0.5 0.5 E", rewind: true } ] }, ...append ])
        expect((await animsOf(0)).main.at(-1)?.path).toBe(`M 0.29236 0.00093 L 0.29236 ${Number((0.00093 - 1 / 7.5).toFixed(5))} E`)
        /*  an absolute curve ends at its last point (pptc's moves along
            a curved connector write such)  */
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "replace", steps: [
            { target: "Token", type: "path", effect: "lineRight", path: "M 0 0 C 0.1 0.1 0.2 0.1 0.3 0 E" } ] }, ...append ])
        expect((await animsOf(0)).main.at(-1)?.path).toBe(`M 0.3 0 L 0.3 ${Number((-1 / 7.5).toFixed(5))} E`)
        /*  a relative curve: where it ends is not followed  */
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "replace", steps: [
            { target: "Token", type: "path", effect: "lineRight", path: "M 0 0 c 0.1 0.1 0.2 0.1 0.3 0 E" } ] } ])
        expect(await errorOf(append)).toMatchObject({ code: "E_SCHEMA",
            message: expect.stringMatching(/steps\[0\]: 'Token-[^']*' was moved before in the sequence appended to, on a relative curve in its motion path/) })
        expect(await errorOf([ { op: "anim.explain", slide: "0", mode: "append", steps: [ { move: { el: "Token", along: "Req" } } ] } ]))
            .toMatchObject({ code: "E_SCHEMA" })
        /*  explained anew, or without a move of it: fine  */
        expect(await errorOf([ { op: "anim.explain", slide: "0", mode: "append", steps: [ { highlight: { el: "Server" } } ] } ])).toBeNull()
        expect(await errorOf([ { ...append[0], mode: "replace" } ])).toBeNull()
    })

    it("leaves on a slide.morph copy no notes of the timeline it drops; the other paragraphs stay", async () => {
        await apply(deck, [
            { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "Server" ], say: "Haupt." } ] },
            { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [ { show: [ "DB" ], say: "Klick." } ] }
        ])
        await apply(deck, [ { op: "slide.fill", slide: "0", notes: [ { runs: [ { text: "Einleitung.", bold: true } ] },
            { text: "[1] Haupt." }, { text: "[Knopf 1] Klick." }, { text: "[Andere 1] bleibt." }, { text: "Nachwort." } ] } ])
        await apply(deck, [ { op: "slide.morph", from: "0", changes: [ { op: "el.set", name: "Server", frame: { y: 3 } } ] } ])
        expect(await notesOf(0)).toBe("Einleitung.\n[1] Haupt.\n[Knopf 1] Klick.\n[Andere 1] bleibt.\nNachwort.")
        expect(await notesOf(1)).toBe("Einleitung.\n[Andere 1] bleibt.\nNachwort.")
        expect((await stateOf(deck)).slides[1]?.notesParagraphs?.[0]).toMatchObject({ runs: [ { text: "Einleitung.", bold: true } ] })
        /*  an explainer on the copy numbers from 1  */
        await apply(deck, [ { op: "anim.explain", slide: "1", mode: "append", steps: [ { show: [ "Server" ], say: "Neu." } ] } ])
        expect(await notesOf(1)).toBe("Einleitung.\n[Andere 1] bleibt.\nNachwort.\n[1] Neu.")
        /*  in one document: the paragraphs the explainer just wrote go too  */
        await apply(deck, [ { op: "anim.explain", slide: "1", mode: "replace", steps: [ { show: [ "DB" ], say: "Eins." } ] },
            { op: "slide.morph", from: "1", changes: [] } ])
        expect(await notesOf(1)).toBe("Einleitung.\n[Andere 1] bleibt.\nNachwort.\n[1] Eins.")
        expect(await notesOf(2)).toBe("Einleitung.\n[Andere 1] bleibt.\nNachwort.")
        expect(await verifyFile(deck)).toEqual([])
    })

    it("keeps on a slide.morph copy of a slide without a timeline the author's own [n] notes", async () => {
        await apply(deck, [ { op: "slide.fill", slide: "0", notes: "[1] Quelle: Smith 2020\nFreier Text\n[2] Zweite Quelle" } ])
        await apply(deck, [ { op: "slide.morph", from: "0", changes: [] } ])
        expect(await notesOf(1)).toBe("[1] Quelle: Smith 2020\nFreier Text\n[2] Zweite Quelle")
    })

    it("takes in a text.replace of the notes planned before it", async () => {
        const result = await executeOps(deck, { ops: [
            { op: "text.replace", find: "Einleitung", replace: "Vorwort", slide: "0", notes: true },
            { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "Server" ], say: "Eins." } ] }
        ] } as never, OPTS) as unknown as { result: { replacements: { count: number }[] } }
        expect(await notesOf(0)).toBe("Vorwort.\n[1] Eins.")
        expect(result.result.replacements[0]?.count).toBe(1)
        /*  an explainer that leaves the notes alone: the engine replaces
            in them, counted once  */
        const again = await executeOps(deck, { ops: [
            { op: "text.replace", find: "Vorwort", replace: "Einleitung", slide: "0", notes: true },
            { op: "anim.explain", slide: "0", mode: "append", steps: [ { show: [ "DB" ] } ] }
        ] } as never, OPTS) as unknown as { result: { replacements: { count: number }[] } }
        expect(await notesOf(0)).toBe("Einleitung.\n[1] Eins.")
        expect(again.result.replacements[0]?.count).toBe(1)
    })
})

describe("anim.explain: sends, rings, dims, item effects, ease, curves", () => {
    /*  the fixture's slide: 12191695 x 6858000 EMU  */
    const w = 12191695 / 914400
    const h = 7.5
    const f = (v: number, of: number): number => Number((v / of).toFixed(5))
    /*  a labelled packet above Req, centred on (4, 2.15)  */
    const packet = { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "roundRect", name: "Paket",
        frame: { x: 3.2, y: 2, w: 1.6, h: 0.3 }, text: "GET /", fill: "accent2" } ] }

    /**  the elements of a slide by name, the generated suffixes left out  */
    const shapesOf = async (index: number): Promise<{ name: string, frame: { x: number, y: number } | null, border?: FillInfo,
        borderPt?: number, fill?: FillInfo }[]> =>
        ((await stateOf(deck)).slides[index]?.shapes ?? []).map((sh) => ({ name: sh.name.replace(/-[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/, ""),
            frame: sh.frame, ...sh.border !== undefined && { border: sh.border }, ...sh.borderPt !== undefined && { borderPt: sh.borderPt },
            ...sh.fill !== undefined && { fill: sh.fill } }))

    it("sends a packet along straight and elbow connectors: from the connector's start, its frame kept, a ring or a pulse on arrival", async () => {
        const warnings = await apply(deck, [ packet, { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { send: { el: "Paket", along: "Req" }, highlight: { el: "Server" }, say: "Hin." },
            { send: { el: "Paket", along: "Query", arrive: "pulse" } },
            { send: { el: "Paket", along: "Req", reverse: true, arrive: "none" } } ] } ])
        expect(warnings).toEqual([])
        const anims = await animsOf(0)
        expect(short(anims.main)).toEqual([
            "click entrance:zoom Paket", "with path:lineRight Paket", "with exit:zoom Paket",
            "with entrance:appear PptcRipple", "with path:lineRight PptcRipple", "with emphasis:growShrink PptcRipple",
            "with exit:fade PptcRipple", "with emphasis:changeFillColor Server",
            "click entrance:zoom Paket", "with path:lineRight Paket", "with exit:zoom Paket", "with emphasis:flashBulb DB",
            "with emphasis:changeFillColor Server",
            "click entrance:zoom Paket", "with path:lineRight Paket", "with exit:zoom Paket"
        ])
        /*  in 0.25 s, along in 1 s, out in 0.25 s after it; the ring 0.01 s
            after the jump, 400 % in 0.6 s and back, fading from 40 % of the
            grow on; the highlight on
            arrival, its way back at the next step's start  */
        expect(anims.main.slice(0, 8).map((s) => [ s.dir ?? "", s.duration ?? 0, s.delay ?? 0, s.amount ?? 0, s.rewind ?? false ])).toEqual([
            [ "in", 0.25, 0, 0, false ], [ "", 1, 0, 0, false ], [ "out", 0.25, 1, 0, false ], [ "", 0, 1.01, 0, false ],
            [ "", 0.01, 1, 0, false ], [ "", 0.6, 1.01, 400, true ], [ "", 0.36, 1.25, 0, false ], [ "", 0.5, 1, 0, false ] ])
        expect(anims.main[11]).toMatchObject({ delay: 1 })
        expect(anims.main[12]?.delay).toBeUndefined()
        /*  the paths from the packet's centre (4, 2.15): Req from the
            client's right side (3, 2.5), Query from the server's right
            side (7, 2.5) to the DB's top (10, 4), Req back  */
        const paths = anims.main.filter((s) => s.type === "path").map((s) => s.path)
        const ring = (await shapesOf(0)).find((sh) => sh.name === "PptcRipple")
        expect(ring?.frame?.x).toBeGreaterThan(w)
        /*  a clear ring: a 3 pt line in accent2 (C0504D in the fixture), no fill  */
        expect([ ring?.border, ring?.borderPt, ring?.fill ]).toEqual([ "C0504D", 3, undefined ])
        const centre = { x: (ring?.frame?.x ?? 0) + 0.15, y: (ring?.frame?.y ?? 0) + 0.15 }
        expect(paths).toEqual([ `M ${f(-1, w)} ${f(0.35, h)} L ${f(1, w)} ${f(0.35, h)} E`, `M 0 0 L ${f(6 - centre.x, w)} ${f(2.5 - centre.y, h)} E`,
            `M ${f(3, w)} ${f(0.35, h)} L ${f(6, w)} ${f(0.35, h)} L ${f(6, w)} ${f(1.85, h)} E`, `M ${f(1, w)} ${f(0.35, h)} L ${f(-1, w)} ${f(0.35, h)} E` ])
        /*  the packet stays a label at its place; the ring jumps at one
            speed, the packet eases in and out  */
        expect(offOf(await slideDoc(deck, 0), "Paket")).toEqual({ x: 3.2, y: 2 })
        expect(anims.main.filter((s) => s.type === "path").map((s) => s.ease ?? "smooth")).toEqual([ "smooth", "linear", "smooth", "smooth" ])
        expect(timingText(await slideDoc(deck, 0))).toMatch(/presetClass="path" presetSubtype="0" accel="50000" decel="50000"/)
        expect(await notesOf(0)).toBe("Einleitung.\n[1] Hin.")
        expect(await verifyFile(deck)).toEqual([])
    })

    it("chains a waited step after a send step's whole time group, the ring included", async () => {
        await apply(deck, [ packet, { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { send: { el: "Paket", along: "Req" }, wait: 0 }, { show: [ "DB" ], wait: 0 } ] } ])
        const clicks = elements(await slideDoc(deck, 0), "p:par").filter((p) => p.parentNode?.parentNode?.parentNode?.nodeName === "p:seq")
        const groups = elements(clicks[0] as Element, "p:par").filter((p) => p.parentNode?.parentNode === firstElement(clicks[0] as Element, "p:cTn"))
        /*  the ring ends at 1.01 + 0.6 s  */
        expect(groups.map((g) => firstElement(g, "p:cond")?.getAttribute("delay"))).toEqual([ "0", "1610" ])
    })

    it("times a send by its travel time: exit, ring, arrival highlight and the waited step after it (defaults.move.duration 2)", async () => {
        await apply(deck, [ packet, { op: "anim.explain", slide: "0", mode: "replace", defaults: { move: { duration: 2 } }, steps: [
            { send: { el: "Paket", along: "Req" }, highlight: { el: "Server" }, wait: 0 }, { show: [ "DB" ], wait: 0 } ] } ])
        const main = (await animsOf(0)).main
        expect(main.slice(0, 8).map((s) => [ `${s.type}:${s.effect}`, s.duration ?? 0, s.delay ?? 0 ])).toEqual([
            [ "entrance:zoom", 0.25, 0 ], [ "path:lineRight", 2, 0 ], [ "exit:zoom", 0.25, 2 ], [ "entrance:appear", 0, 2.01 ],
            [ "path:lineRight", 0.01, 2 ], [ "emphasis:growShrink", 0.6, 2.01 ], [ "exit:fade", 0.36, 2.25 ],
            [ "emphasis:changeFillColor", 0.5, 2 ] ])
        /*  the waited step after it: at the ring's end, 2.01 + 0.6 s  */
        const clicks = elements(await slideDoc(deck, 0), "p:par").filter((p) => p.parentNode?.parentNode?.parentNode?.nodeName === "p:seq")
        const groups = elements(clicks[0] as Element, "p:par").filter((p) => p.parentNode?.parentNode === firstElement(clicks[0] as Element, "p:cTn"))
        expect(groups.map((g) => firstElement(g, "p:cond")?.getAttribute("delay"))).toEqual([ "0", "2610" ])
    })

    it("takes the packet's entrance and exit from defaults.send -- the exit still at the end of the travel -- and checks them", async () => {
        await apply(deck, [ packet, { op: "anim.explain", slide: "0", mode: "replace", defaults: { send: {
            show: { effect: "fade", duration: 0.5 }, hide: { effect: "wipe", dir: "right", duration: 0.75 } } },
        steps: [ { send: { el: "Paket", along: "Req", arrive: "none" } } ] } ])
        expect((await animsOf(0)).main.map((s) => [ `${s.type}:${s.effect}`, s.dir ?? "", s.duration ?? 0, s.delay ?? 0 ])).toEqual([
            [ "entrance:fade", "", 0.5, 0 ], [ "path:lineRight", "", 1, 0 ], [ "exit:wipe", "right", 0.75, 1 ] ])
        const fail = async (send: unknown): Promise<{ code: string, message: string } | null> => await errorOf([ { op: "anim.explain",
            slide: "0", mode: "replace", defaults: { send }, steps: [ { send: { el: "Paket", along: "Req" } } ] } ])
        expect(await fail({ hide: { effect: "nope" } }))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringMatching(/defaults\.send\.hide: unknown exit effect 'nope' -- valid: .*zoom/) })
        expect(await fail({ show: { effect: "fade", dir: "left" } }))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("defaults.send.show: entrance effect 'fade' takes no 'dir'") })
        expect(await fail({ show: { effect: "appear", duration: 1 } }))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("defaults.send.show: entrance effect 'appear' has no duration") })
    })

    it("fails at plan time on an el.rm of a connector a send follows; a ring whose element goes plays at the connector's end", async () => {
        const send = { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] }
        expect(await errorOf([ packet, send, { op: "el.rm", slide: "0", name: "Req" } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringMatching(/connector 'Req-[^']*' guides the send of 'Paket' .* remove that step first/) })
        expect(await errorOf([ packet, send, { op: "el.rm", slide: "0", name: "Server" } ])).toBeNull()
        /*  Req's end stays where it was: the server's left side (5, 2.5)  */
        const ring = (await shapesOf(0)).find((sh) => sh.name === "PptcRipple")
        expect((await animsOf(0)).main.find((s) => s.target === "PptcRipple" && s.type === "path")?.path)
            .toBe(`M 0 0 L ${f(5 - (ring?.frame?.x ?? 0) - 0.15, w)} ${f(2.5 - (ring?.frame?.y ?? 0) - 0.15, h)} E`)
        expect(await verifyFile(deck)).toEqual([])
    })

    it("drops a send's ring with its packet: no orphan ring, the helper gone, the connector free to go", async () => {
        const send = { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] }
        const left = async (): Promise<string[]> => [ ...short((await animsOf(0)).main),
            ...(await shapesOf(0)).filter((sh) => sh.name === "PptcRipple").map((sh) => sh.name) ]
        /*  the packet, then its connector  */
        expect(await errorOf([ packet, send, { op: "el.rm", slide: "0", name: "Paket" }, { op: "el.rm", slide: "0", name: "Req" } ])).toBeNull()
        expect(await left()).toEqual([])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("drops a send's ring with its packet before the element it arrives at and its connector go", async () => {
        expect(await errorOf([ packet, { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] },
            { op: "el.rm", slide: "0", name: "Paket" }, { op: "el.rm", slide: "0", name: "Server" }, { op: "el.rm", slide: "0", name: "Req" } ]))
            .toBeNull()
        expect(short((await animsOf(0)).main)).toEqual([])
        expect((await shapesOf(0)).some((sh) => sh.name === "PptcRipple")).toBe(false)
        expect(await verifyFile(deck)).toEqual([])
    })

    it("drops the rings an earlier apply wrote with their packet: the other packets' rings and the steps stay", async () => {
        await apply(deck, [ packet, { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "roundRect", name: "Antwort",
            frame: { x: 7.2, y: 3.4, w: 1.4, h: 0.3 }, text: "200 OK", fill: "accent3" } ] },
        { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" }, highlight: { el: "Server" } },
            { send: { el: "Antwort", along: "Query" } }, { send: { el: "Paket", along: "Req", reverse: true } }, { show: [ "DB" ] } ] },
        { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [ { send: { el: "Paket", along: "Query" } } ] } ])
        const rings = (steps: AnimStepInfo[]): number => steps.filter((s) => typeof s.target === "string" && s.target.startsWith("PptcRipple")).length
        expect(rings((await animsOf(0)).main)).toBe(12)
        /*  a later apply removes one packet: its sends and their rings
            go, the other packet's ring and every other effect stay  */
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Paket" } ])
        const anims = await animsOf(0)
        expect(short(anims.main)).toEqual([
            "click emphasis:changeFillColor Server",
            "click entrance:zoom Antwort", "with path:lineRight Antwort", "with exit:zoom Antwort",
            "with entrance:appear PptcRipple", "with path:lineRight PptcRipple", "with emphasis:growShrink PptcRipple",
            "with exit:fade PptcRipple", "with emphasis:changeFillColor Server",
            "click entrance:fade DB" ])
        /*  the trigger's sequence went with its only packet, its helper
            with it; the main helper rings for the other packet  */
        expect(anims.triggers).toEqual([])
        expect((await shapesOf(0)).filter((sh) => sh.name.startsWith("PptcRipple")).map((sh) => sh.name)).toEqual([ "PptcRipple" ])
        expect(await verifyFile(deck)).toEqual([])
        /*  the last packet goes: the helper goes with its last ring  */
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Antwort" } ])
        expect(short((await animsOf(0)).main)).toEqual([ "click emphasis:changeFillColor Server", "click emphasis:changeFillColor Server",
            "click entrance:fade DB" ])
        expect((await shapesOf(0)).some((sh) => sh.name.startsWith("PptcRipple"))).toBe(false)
        expect(await verifyFile(deck)).toEqual([])
    })

    it("the content guard lets exactly the rings of a removed packet go", async () => {
        await apply(deck, [ packet, { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { send: { el: "Paket", along: "Req" } }, { send: { el: "Token", along: "Query" } } ] } ])
        const part = (await stateOf(deck)).slides[0]?.part as string
        const before = await JSZip.loadAsync(readFileSync(deck))
        const source = await before.file(part)?.async("string") as string
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Paket" } ])
        const out = await (await JSZip.loadAsync(readFileSync(deck))).file(part)?.async("string") as string
        const ringId = /<p:cNvPr id="(\d+)" name="PptcRipple"/.exec(source)?.[1] as string
        const paketId = /<p:cNvPr id="(\d+)" name="Paket-/.exec(source)?.[1] as string
        const check = async (xml: string, nth: number[]): Promise<string> => {
            const zip = await JSZip.loadAsync(readFileSync(deck))
            zip.file(part, xml)
            return (await verifyContent(before, await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" })), [ { source: part,
                label: "#0", notes: false, assets: "any", grow: { images: [], fallbacks: 0, charts: 0 },
                timing: { adds: false, clears: [ { seq: "main", target: Number(ringId), nth } ] } } ])).blocked.join(" ")
        }
        expect(out).not.toContain(`spid="${paketId}"`)
        expect(await check(out, [ 0, 1, 2, 3 ])).toBe("")
        /*  the other packet's ring must stay  */
        expect(await check(out, [ 0, 1, 2 ])).toMatch(/would change or go although no op removed it/)
    })

    it("drops a send's ring with a group that holds its packet and its connector", async () => {
        expect(await errorOf([ packet, { op: "el.group", slide: "0", els: [ "Paket", "Req" ], name: "Hop" },
            { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: [ "Hop", "Paket" ], along: [ "Hop", "Req" ] } } ] },
            { op: "el.rm", slide: "0", name: "Hop" } ])).toBeNull()
        expect(short((await animsOf(0)).main)).toEqual([])
        expect((await shapesOf(0)).some((sh) => sh.name === "PptcRipple")).toBe(false)
        expect(await verifyFile(deck)).toEqual([])
    })

    it("rings again when one document removes the slide's helper and adds a new one (its id not the removed one's)", async () => {
        const send = { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] }
        await apply(deck, [ packet, send ])
        for (const mode of [ "replace", "append" ]) {
            await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "DB" ] } ] }, { ...send, mode } ])
            expect(short((await animsOf(0)).main).filter((x) => x.includes("PptcRipple")))
                .toEqual([ "with entrance:appear PptcRipple", "with path:lineRight PptcRipple", "with emphasis:growShrink PptcRipple",
                    "with exit:fade PptcRipple" ])
            expect((await shapesOf(0)).filter((sh) => sh.name === "PptcRipple")).toHaveLength(1)
            expect(await verifyFile(deck)).toEqual([])
        }
    })

    it("removes a ring helper left without rings: its trigger removed later, its rings cleared (anim.clear, anim.set replace)", async () => {
        const helpers = async (): Promise<string[]> => (await shapesOf(0)).filter((sh) => sh.name.startsWith("PptcRipple")).map((sh) => sh.name)
        await apply(deck, [ packet, { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [
            { send: { el: "Paket", along: "Req" } } ] } ])
        expect(await helpers()).toEqual([ "PptcRipple Knopf" ])
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Knopf" } ])
        expect(await helpers()).toEqual([])
        const send = { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] }
        await apply(deck, [ send ])
        await apply(deck, [ { op: "anim.clear", slide: "0" } ])
        expect(await helpers()).toEqual([])
        await apply(deck, [ send ])
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "replace", steps: [ { target: "DB", type: "entrance", effect: "fade" } ] } ])
        expect(await helpers()).toEqual([])
        /*  a replace that animates the helper again keeps it  */
        await apply(deck, [ send ])
        const back = (await animsOf(0)).main
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "replace", steps: back.map((x) => ({ ...x,
            target: x.target === "PptcRipple" ? x.target : "Paket" })) } ])
        expect(await helpers()).toEqual([ "PptcRipple" ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("keeps one ring helper for a trigger renamed since: the explainer on its new name takes it over", async () => {
        const helpers = async (): Promise<string[]> => (await shapesOf(0)).filter((sh) => sh.name.startsWith("PptcRipple")).map((sh) => sh.name)
        const explain = (click: string): unknown => ({ op: "anim.explain", slide: "0", on: { click }, mode: "replace", steps: [
            { send: { el: "Paket", along: "Req" } } ] })
        await apply(deck, [ packet, explain("Knopf") ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "Knopf", rename: "Start" }, explain("Start") ])
        expect(await helpers()).toEqual([ "PptcRipple Start" ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "Start", rename: "Go" } ])
        await apply(deck, [ explain("Go") ])
        expect(await helpers()).toEqual([ "PptcRipple Go" ])
        expect((await animsOf(0)).triggers.map((t) => [ t.click, t.steps.filter((x) => x.target === "PptcRipple Go").length ]))
            .toEqual([ [ "Go", 4 ] ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("gives a renamed trigger and a new trigger under its old name a ring helper each", async () => {
        const helpers = async (): Promise<string[]> => (await shapesOf(0)).filter((sh) => sh.name.startsWith("PptcRipple")).map((sh) => sh.name)
        const rings = async (): Promise<[ unknown, string[] ][]> => (await animsOf(0)).triggers.map((t) => [ t.click,
            [ ...new Set(t.steps.filter((x) => typeof x.target === "string" && x.target.startsWith("PptcRipple")).map((x) => x.target as string)) ] ])
        const explain = (steps: unknown[]): unknown => ({ op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps })
        const renamed = [ { op: "el.set", slide: "0", name: "Knopf", rename: "Start" }, { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "rect", name: "Knopf", frame: { x: 11.5, y: 5.8, w: 1, h: 0.5 }, text: "Neu", fill: "accent3" } ] } ]
        await apply(deck, [ packet, explain([ { send: { el: "Paket", along: "Req" } } ]) ])
        expect(await helpers()).toEqual([ "PptcRipple Knopf" ])
        /*  one document: the old trigger's helper follows its new name,
            the new trigger gets its own  */
        await apply(deck, [ ...renamed, explain([ { send: { el: "Token", along: "Query" } } ]) ])
        expect((await helpers()).sort()).toEqual([ "PptcRipple Knopf", "PptcRipple Start" ])
        expect(await rings()).toEqual([ [ "Start", [ "PptcRipple Start" ] ], [ "Knopf", [ "PptcRipple Knopf" ] ] ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("keeps a renamed trigger's ring helper when a new trigger under its old name is explained without rings", async () => {
        const helpers = async (): Promise<string[]> => (await shapesOf(0)).filter((sh) => sh.name.startsWith("PptcRipple")).map((sh) => sh.name)
        await apply(deck, [ packet, { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [
            { send: { el: "Paket", along: "Req" } } ] } ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "Knopf", rename: "Start" } ])
        await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "Knopf",
            frame: { x: 11.5, y: 5.8, w: 1, h: 0.5 }, text: "Neu", fill: "accent3" } ] },
        { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [ { show: [ "DB" ] } ] } ])
        expect(await helpers()).toEqual([ "PptcRipple Start" ])
        const start = (await animsOf(0)).triggers.find((t) => t.click === "Start")
        expect(start?.steps.filter((x) => x.target === "PptcRipple Start")).toHaveLength(4)
        expect(await verifyFile(deck)).toEqual([])
    })

    it("takes no element of the user's for a ring helper: one on the slide or filled is no helper, whatever its name", async () => {
        await apply(deck, [ packet, { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "rect", name: "PptcRipple Deko", frame: { x: 11, y: 0.2, w: 1, h: 0.5 } },
            { type: "shape", shape: "ellipse", name: "PptcRipple Punkt", frame: { x: 14, y: 0.5, w: 0.3, h: 0.3 }, fill: "accent1" } ] } ])
        /*  an el.rm and a replace without rings leave them alone (no idle
            helper to remove)  */
        await apply(deck, [ { op: "el.rm", slide: "0", name: "Token" },
            { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "DB" ] } ] } ])
        expect((await shapesOf(0)).filter((sh) => sh.name.startsWith("PptcRipple")).map((sh) => sh.name)).toEqual([ "PptcRipple Deko",
            "PptcRipple Punkt" ])
        /*  one of the helper's exact name on the slide is no ring of pptc  */
        await apply(deck, [ { op: "el.set", slide: "0", name: "PptcRipple Deko", rename: "PptcRipple" } ])
        expect(await errorOf([ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("'PptcRipple' that is no arrival ring of pptc") })
        expect(await verifyFile(deck)).toEqual([])
    })

    it("brings a reused ring helper to the front: a shape added since never covers its rings", async () => {
        const send = { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] }
        const cover = (name: string): unknown => ({ op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name,
            frame: { x: 11, y: 1, w: 1, h: 0.5 } } ] })
        await apply(deck, [ packet, send ])
        await apply(deck, [ cover("Deckel"), send ])
        expect((await shapesOf(0)).at(-1)?.name).toBe("PptcRipple")
        /*  so in one document  */
        await apply(deck, [ cover("Platte"), { ...send, mode: "append" } ])
        expect((await shapesOf(0)).at(-1)?.name).toBe("PptcRipple")
        expect(await verifyFile(deck)).toEqual([])
    })

    it("keeps one ring helper per sequence: reused, recoloured, removed by an explainer without rings, a trigger's own", async () => {
        const ops = [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] } ]
        await apply(deck, [ packet, ...ops ])
        const once = timingText(await slideDoc(deck, 0))
        await apply(deck, ops)
        expect(timingText(await slideDoc(deck, 0))).toBe(once)
        expect((await shapesOf(0)).filter((sh) => sh.name.startsWith("PptcRipple")).map((sh) => sh.name)).toEqual([ "PptcRipple" ])
        /*  an explainer appended without a ring keeps it; a colour given
            recolours it  */
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "append", steps: [ { show: [ "DB" ] } ] } ])
        expect((await shapesOf(0)).some((sh) => sh.name === "PptcRipple")).toBe(true)
        await apply(deck, [ { ...ops[0], defaults: { send: { ripple: { color: "00B050" } } } } ])
        expect((await shapesOf(0)).find((sh) => sh.name === "PptcRipple")?.border).toBe("00B050")
        /*  a trigger's explainer has its own; replacing the main one
            without a ring removes the main one's  */
        await apply(deck, [ { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "replace", steps: [
            { send: { el: "Token", along: "Query" } } ] } ])
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "DB" ] } ] } ])
        expect((await shapesOf(0)).filter((sh) => sh.name.startsWith("PptcRipple")).map((sh) => sh.name)).toEqual([ "PptcRipple Knopf" ])
        const anims = await animsOf(0)
        expect(short(anims.main)).toEqual([ "click entrance:fade DB" ])
        expect(anims.triggers[0]?.steps.some((s) => s.target === "PptcRipple Knopf")).toBe(true)
        /*  in one document: a ring planned and dropped again  */
        await apply(deck, [ ...ops, { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "Paket" ] } ] } ])
        expect((await shapesOf(0)).some((sh) => sh.name === "PptcRipple")).toBe(false)
        expect(await verifyFile(deck)).toEqual([])
    })

    it("keeps the ring helper with slide.copy, drops it on a slide.morph copy, takes its effects along on el.rm", async () => {
        const result = await executeOps(deck, { ops: [ packet, { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { send: { el: "Paket", along: "Req" } } ] }, { op: "slide.copy", slide: "0" },
        { op: "slide.morph", from: "0", changes: [ { op: "el.set", name: "Server", frame: { y: 3 } } ] } ] } as never, OPTS) as unknown as
            { result: { morph: { fadeOut: string[], fadeIn: string[] }[] } }
        expect((await shapesOf(1)).some((sh) => sh.name === "PptcRipple")).toBe(false)
        expect((await shapesOf(2)).some((sh) => sh.name === "PptcRipple")).toBe(true)
        expect(short((await animsOf(2)).main)).toContain("with exit:fade PptcRipple")
        expect(JSON.stringify(result.result.morph)).not.toContain("PptcRipple")
        /*  an existing helper on a later Morph copy  */
        await apply(deck, [ { op: "slide.morph", from: "2", changes: [] } ])
        expect((await shapesOf(3)).some((sh) => sh.name === "PptcRipple")).toBe(false)
        await apply(deck, [ { op: "el.rm", slide: "0", name: "PptcRipple" } ])
        expect(short((await animsOf(0)).main)).toEqual([ "click entrance:zoom Paket", "with path:lineRight Paket", "with exit:zoom Paket" ])
        expect(await verifyFile(deck)).toEqual([])
    })

    it("the content guard expects the ring helper the plan adds or removes", async () => {
        await apply(deck, [ packet ])
        const part = (await stateOf(deck)).slides[0]?.part as string
        const before = await JSZip.loadAsync(readFileSync(deck))
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] } ])
        const bytes = readFileSync(deck)
        const out = await (await JSZip.loadAsync(bytes)).file(part)?.async("string") as string
        const sabotaged = async (edit: (xml: string) => string): Promise<JSZip> => {
            const zip = await JSZip.loadAsync(bytes)
            zip.file(part, edit(out))
            return await JSZip.loadAsync(await zip.generateAsync({ type: "nodebuffer" }))
        }
        const blocked = async (zip: JSZip, present: boolean): Promise<string> => (await verifyContent(before, zip, [ { source: part, label: "#0",
            notes: true, assets: "grow", grow: { images: [], fallbacks: 0, charts: 0 }, timing: { adds: true, clears: [] },
            helpers: [ { name: "PptcRipple", present } ] } ])).blocked.join(" ")
        expect(await blocked(await JSZip.loadAsync(bytes), true)).toBe("")
        expect(await blocked(await JSZip.loadAsync(bytes), false)).toMatch(/the arrival-ring helper 'PptcRipple' would stay/)
        const ring = /<p:sp><p:nvSpPr><p:cNvPr id="\d+" name="PptcRipple"\/>[\s\S]*?<\/p:sp>/.exec(out)?.[0] as string
        expect(await blocked(await sabotaged((xml) => xml.replace(ring, "")), true)).toMatch(/'PptcRipple' would be missing/)
        expect(await blocked(await sabotaged((xml) => xml.replace(ring, `${ring}${ring}`)), true)).toMatch(/would be there twice/)
    })

    it("arrives at the element the connector's end is glued to (reverse: its start); curved connectors too", async () => {
        await apply(deck, [ packet, { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { send: { el: "Paket", along: "Bogen", reverse: true, arrive: "pulse" } }, { send: { el: "Paket", along: "Bogen" } } ] } ])
        const main = (await animsOf(0)).main
        expect(short(main).filter((s) => s.includes("flashBulb"))).toEqual([ "with emphasis:flashBulb Client" ])
        /*  Bogen from the client's bottom (2, 3) to the DB's left side
            (9, 4.5): a curve; back from its end to its start  */
        const paths = main.filter((s) => s.type === "path" && s.target !== "PptcRipple").map((s) => s.path as string)
        expect(paths[0]).toMatch(new RegExp(`^M ${f(5, w)} ${f(2.35, h)} C (\\S+ ){4}${f(-2, w)} ${f(0.85, h)} E$`))
        expect(paths[1]).toMatch(new RegExp(`^M ${f(-2, w)} ${f(0.85, h)} C (\\S+ ){4}${f(5, w)} ${f(2.35, h)} E$`))
        /*  the ring at the DB's centre (10, 4.5)  */
        const ring = (await shapesOf(0)).find((sh) => sh.name === "PptcRipple")
        expect(main.find((s) => s.target === "PptcRipple" && s.type === "path")?.path)
            .toBe(`M 0 0 L ${f(10 - (ring?.frame?.x ?? 0) - 0.15, w)} ${f(4.5 - (ring?.frame?.y ?? 0) - 0.15, h)} E`)
        expect(await verifyFile(deck)).toEqual([])
    })

    describe("along a flipped, rotated and grouped curved connector: the path from glued site to glued site, the ring at the arrival's centre", () => {
        /**  the absolute start and end of a path (inches) drawn from an
             element's centre  */
        const ends = (path: string, centre: { x: number, y: number }): { x: number, y: number }[] => {
            const v = path.replace(/ E$/, "").split(" ").filter((t) => !/^[MLC]$/.test(t)).map(Number)
            return [ [ v[0], v[1] ], [ v.at(-2), v.at(-1) ] ].map(([ x, y ]) => ({ x: centre.x + (x as number) * w, y: centre.y + (y as number) * h }))
        }
        const close = (got: { x: number, y: number }[], want: { x: number, y: number }[]): void => {
            expect(got).toHaveLength(want.length)
            got.forEach((p, i) => {
                expect(p.x).toBeCloseTo(want[i]?.x as number, 3)
                expect(p.y).toBeCloseTo(want[i]?.y as number, 3)
            })
        }
        /**  where the ring helper's jump ends (its centre on the slide)  */
        const ringAt = async (main: AnimStepInfo[]): Promise<{ x: number, y: number }> => {
            const ring = (await shapesOf(0)).find((sh) => sh.name === "PptcRipple")
            const centre = { x: (ring?.frame?.x ?? 0) + 0.15, y: (ring?.frame?.y ?? 0) + 0.15 }
            return ends(main.find((s) => s.target === "PptcRipple" && s.type === "path")?.path as string, centre)[1] as { x: number, y: number }
        }
        const steps = (along: unknown): unknown[] => [ { send: { el: "Paket", along } }, { move: { el: "Token", along } } ]

        it("flipped: from the DB's left side back to the client's bottom", async () => {
            await apply(deck, [ packet, { op: "el.add", slide: "0", elements: [ { type: "connector", name: "Zurueck",
                from: { el: "DB", side: "left" }, to: { el: "Client", side: "bottom" }, route: "curved" } ] },
            { op: "anim.explain", slide: "0", mode: "replace", steps: steps("Zurueck") } ])
            const doc = await slideDoc(deck, 0)
            const xfrm = firstElement(shapeNamed(doc, "Zurueck"), "a:xfrm") as Element
            expect([ xfrm.getAttribute("flipH"), xfrm.getAttribute("flipV") ]).toEqual([ "1", "1" ])
            const main = (await animsOf(0)).main
            const paths = main.filter((s) => s.type === "path" && s.target !== "PptcRipple").map((s) => s.path as string)
            close(ends(paths[0] as string, { x: 4, y: 2.15 }), [ { x: 9, y: 4.5 }, { x: 2, y: 3 } ])
            /*  the token put on the start: its centre at the DB's left side  */
            expect(offOf(doc, "Token")).toEqual({ x: 8.85, y: 4.35 })
            close(ends(paths[1] as string, { x: 9, y: 4.5 }), [ { x: 9, y: 4.5 }, { x: 2, y: 3 } ])
            /*  the ring at the client's centre  */
            close([ await ringAt(main) ], [ { x: 2, y: 2.5 } ])
            expect(await verifyFile(deck)).toEqual([])
        })

        it("rotated: leaving the client downwards, entering the DB from the left (a quarter turn)", async () => {
            await apply(deck, [ packet, { op: "anim.explain", slide: "0", mode: "replace", steps: steps("Bogen") } ])
            const doc = await slideDoc(deck, 0)
            expect(Number((firstElement(shapeNamed(doc, "Bogen"), "a:xfrm") as Element).getAttribute("rot") ?? "0") % 21600000).not.toBe(0)
            const main = (await animsOf(0)).main
            const paths = main.filter((s) => s.type === "path" && s.target !== "PptcRipple").map((s) => s.path as string)
            close(ends(paths[0] as string, { x: 4, y: 2.15 }), [ { x: 2, y: 3 }, { x: 9, y: 4.5 } ])
            expect(offOf(doc, "Token")).toEqual({ x: 1.85, y: 2.85 })
            close(ends(paths[1] as string, { x: 2, y: 3 }), [ { x: 2, y: 3 }, { x: 9, y: 4.5 } ])
            /*  the ring at the DB's centre  */
            close([ await ringAt(main) ], [ { x: 10, y: 4.5 } ])
            expect(await verifyFile(deck)).toEqual([])
        })

        it("grouped, the group scaled: the sites and the arrival where the group shows them", async () => {
            await apply(deck, [ packet, { op: "el.group", slide: "0", els: [ "Client", "DB", "Bogen" ], name: "Gruppe" } ])
            /*  the group shows its children 1.2 times their size  */
            let map = (p: { x: number, y: number }): { x: number, y: number } => p
            await craftSlide(deck, 0, (xml) => {
                const at = xml.indexOf("name=\"Gruppe\"")
                const grp = xml.slice(xml.indexOf("<a:xfrm", at), xml.indexOf("</a:xfrm>", at))
                const num = (tag: string, a: string): number => Number(new RegExp(`<a:${tag} [^>]*${a}="(-?\\d+)"`).exec(grp)?.[1])
                const [ ox, oy, cx, cy, chx, chy ] = [ num("off", "x"), num("off", "y"), num("ext", "cx"), num("ext", "cy"), num("chOff", "x"),
                    num("chOff", "y") ]
                map = (p) => ({ x: (ox + (p.x * 914400 - chx) * 1.2) / 914400, y: (oy + (p.y * 914400 - chy) * 1.2) / 914400 })
                const scaled = grp.replace(`<a:ext cx="${cx}" cy="${cy}"/>`, `<a:ext cx="${Math.round(cx * 1.2)}" cy="${Math.round(cy * 1.2)}"/>`)
                return xml.replace(grp, scaled)
            })
            await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: steps([ "Gruppe", "Bogen" ]) } ])
            const main = (await animsOf(0)).main
            const paths = main.filter((s) => s.type === "path" && s.target !== "PptcRipple").map((s) => s.path as string)
            const [ from, to ] = [ map({ x: 2, y: 3 }), map({ x: 9, y: 4.5 }) ]
            close(ends(paths[0] as string, { x: 4, y: 2.15 }), [ from, to ])
            close(ends(paths[1] as string, from), [ from, to ])
            close([ await ringAt(main) ], [ map({ x: 10, y: 4.5 }) ])
            expect(await verifyFile(deck)).toEqual([])
        })
    })

    it("rings at the end point of a connector glued to nothing there", async () => {
        await apply(deck, [ packet, { op: "el.add", slide: "0", elements: [ { type: "connector", name: "Frei", from: { el: "Client", side: "bottom" },
            to: [ 2, 4.5 ] } ] }, { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Frei" } } ] } ])
        const ring = (await shapesOf(0)).find((sh) => sh.name === "PptcRipple")
        expect((await animsOf(0)).main.find((s) => s.target === "PptcRipple" && s.type === "path")?.path)
            .toBe(`M 0 0 L ${f(2 - (ring?.frame?.x ?? 0) - 0.15, w)} ${f(4.5 - (ring?.frame?.y ?? 0) - 0.15, h)} E`)
    })

    it("moves along a curved connector, back, and appends after the curve", async () => {
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { move: { el: "Token", along: "Bogen" } }, { move: { el: "Token", along: "Bogen", reverse: true } } ] } ])
        /*  the token's centre on Bogen's start, the client's bottom (2, 3)  */
        expect(offOf(await slideDoc(deck, 0), "Token")).toEqual({ x: 1.85, y: 2.85 })
        const paths = (await animsOf(0)).main.map((s) => s.path as string)
        expect(paths[0]).toMatch(new RegExp(`^M 0 0 C (\\S+ ){4}${f(7, w)} ${f(1.5, h)} E$`))
        expect(paths[1]).toMatch(new RegExp(`^M ${f(7, w)} ${f(1.5, h)} C (\\S+ ){4}0 0 E$`))
        /*  the control points leave the client downwards and enter the DB
            from the left  */
        const [ c1x, , , c2y ] = (paths[0] as string).split(" ").slice(4, 8).map(Number)
        expect([ c1x, c2y ]).toEqual([ 0, f(1.5, h) ])
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "append", steps: [ { move: { el: "Token", to: { dx: 1 } } } ] } ])
        expect((await animsOf(0)).main.at(-1)?.path).toBe(`M 0 0 L ${f(1, w)} 0 E`)
        expect(await verifyFile(deck)).toEqual([])
    })

    it("dims and undims: transparency held, then opaque again; checks the dimmed state", async () => {
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [
            { dim: [ "Client", "Server" ] }, { undim: [ "Client" ] }, { undim: [ "Server" ], dim: [ "Client" ] } ] } ])
        const main = (await animsOf(0)).main
        expect(short(main)).toEqual([ "click emphasis:transparency Client", "with emphasis:transparency Server",
            "click emphasis:transparency Client", "click emphasis:transparency Client", "with emphasis:transparency Server" ])
        expect(main.map((s) => s.amount)).toEqual([ 60, 60, 0, 60, 0 ])
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", defaults: { dim: { amount: 40 } }, steps: [ { dim: [ "DB" ] } ] } ])
        expect((await animsOf(0)).main.map((s) => s.amount)).toEqual([ 40 ])
        /*  appended: from what the sequence leaves dimmed  */
        expect(await errorOf([ { op: "anim.explain", slide: "0", mode: "append", steps: [ { dim: [ "DB" ] } ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringMatching(/steps\[0\]: 'DB-[^']*' is dimmed already/) })
        expect(await errorOf([ { op: "anim.explain", slide: "0", mode: "append", steps: [ { undim: [ "DB" ] } ] } ])).toBeNull()
        /*  state reads them back as anim.set takes them (amount 0 too)  */
        const back = (await animsOf(0)).main
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "replace", steps: back.map((s) => ({ ...s, target: "DB" })) } ])
        expect((await animsOf(0)).main).toEqual(back)
        const fail = async (steps: unknown[]): Promise<{ code: string, message: string } | null> =>
            await errorOf([ { op: "anim.explain", slide: "0", mode: "replace", steps } ])
        expect(await fail([ { dim: [ "Client" ] }, { dim: [ "Client" ] } ])).toMatchObject({ message: expect.stringContaining("dimmed already") })
        expect(await fail([ { undim: [ "Client" ] } ])).toMatchObject({ message: expect.stringContaining("is not dimmed at this step") })
        expect(await fail([ { dim: [ "Client" ], undim: [ "Client" ] } ])).toMatchObject({ message: expect.stringContaining("twice in one step") })
        expect(await fail([ { hide: [ "Server" ] }, { dim: [ "Server" ] } ]))
            .toMatchObject({ message: expect.stringMatching(/steps\[1\]: 'Server-[^']*' is hidden at this step -- show it before \(or in\) the step that dims it/) })
        expect(await errorOf([ { op: "anim.add", slide: "0", target: "DB", type: "emphasis", effect: "growShrink", amount: 0 } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("only transparency does") })
    })

    it("shows and hides items with effects of their own, checked against the catalogue", async () => {
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", defaults: { show: { effect: "zoom" } }, steps: [
            { show: [ { el: "Server", effect: "wipe", dir: "left" }, { el: "Text", paragraph: 0, duration: 1 }, "DB" ] },
            { hide: [ { el: "Knopf", effect: "wipe", dir: "right", duration: 0.75 }, "Client" ] } ] } ])
        expect((await animsOf(0)).main.map((s) => [ s.effect, s.dir ?? "", s.duration ?? 0 ])).toEqual([
            [ "wipe", "left", 0.5 ], [ "zoom", "in", 1 ], [ "zoom", "in", 0.5 ], [ "wipe", "right", 0.75 ], [ "fade", "", 0.5 ] ])
        const fail = async (steps: unknown[]): Promise<{ code: string, message: string } | null> =>
            await errorOf([ { op: "anim.explain", slide: "0", mode: "replace", steps } ])
        expect(await fail([ { show: [ "DB", { el: "Server", effect: "nope" } ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringMatching(/steps\[0\]: show\[1\]: unknown entrance effect 'nope' -- valid: .*wipe/) })
        expect(await fail([ { show: [ { el: "Server", effect: "appear", duration: 1 } ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("has no duration of its own -- leave 'duration' out") })
        expect(await fail([ { hide: [ { el: "Server", effect: "fade", dir: "left" } ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("takes no 'dir'") })
    })

    it("moves smooth by default and linear on request; anim.set takes 'ease' for motion paths and state reads it back", async () => {
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { move: { el: "Token", to: { dx: 1 } } },
            { move: { el: "Token", to: { dx: 1 }, ease: "linear" } } ] } ])
        expect((await animsOf(0)).main.map((s) => s.ease)).toEqual([ undefined, "linear" ])
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", defaults: { move: { ease: "linear" } }, steps: [
            { move: { el: "Token", to: { dx: 1 } } }, { move: { el: "Token", to: { dx: 1 }, ease: "smooth" } } ] } ])
        expect((await animsOf(0)).main.map((s) => s.ease)).toEqual([ "linear", undefined ])
        const nodes = [ ...timingText(await slideDoc(deck, 0)).matchAll(/presetClass="path"[^>]*>/g) ].map((m) => m[0].includes("accel"))
        expect(nodes).toEqual([ false, true ])
        /*  the round trip: state -> anim.set keeps it  */
        const back = (await animsOf(0)).main
        const once = timingText(await slideDoc(deck, 0))
        await apply(deck, [ { op: "anim.set", slide: "0", mode: "replace", steps: back.map((s) => ({ ...s, target: "Token" })) } ])
        expect(timingText(await slideDoc(deck, 0))).toBe(once)
        expect(await errorOf([ { op: "anim.add", slide: "0", target: "DB", type: "entrance", effect: "fade", ease: "linear" } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("takes no 'ease' -- only a motion path") })
    })

    it("fails at plan time on sends that cannot play as written", async () => {
        const fail = async (steps: unknown[], more: unknown[] = []): Promise<{ code: string, message: string } | null> =>
            await errorOf([ packet, ...more, { op: "anim.explain", slide: "0", mode: "replace", steps } ])
        /*  a sent element is only ever sent  */
        expect(await fail([ { send: { el: "Paket", along: "Req" } }, { show: [ "Paket" ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("steps[1]: 'Paket' is sent in steps[0] -- an element that is sent is only ever sent") })
        expect(await fail([ { highlight: { el: "Paket" } }, { send: { el: "Paket", along: "Req" } } ]))
            .toMatchObject({ message: expect.stringContaining("leave it out of 'highlight'") })
        expect(await fail([ { send: [ { el: "Paket", along: "Req", arrive: "none" }, { el: "Paket", along: "Query", arrive: "none" } ] } ]))
            .toMatchObject({ message: expect.stringContaining("is sent twice in one step") })
        expect(await fail([ { send: [ { el: "Paket", along: "Req" }, { el: "Token", along: "Query" } ] } ]))
            .toMatchObject({ message: expect.stringContaining("two sends arrive with a ring in one step") })
        expect(await fail([ { send: { el: "Paket", along: "Frei", arrive: "pulse" } } ], [ { op: "el.add", slide: "0", elements: [
            { type: "connector", name: "Frei", from: [ 1, 6.8 ], to: [ 3, 6.8 ] } ] } ]))
            .toMatchObject({ message: expect.stringContaining("'Frei' is glued to nothing at its end: 'arrive': 'pulse'") })
        expect(await fail([ { send: { el: "Paket", along: "Client" } } ])).toMatchObject({ message: expect.stringContaining("is no connector") })
        expect(await fail([ { send: { el: "Req", along: "Query" } } ])).toMatchObject({ message: expect.stringContaining("is a connector") })
        expect(await fail([ { send: { el: "Paket", along: "Req" } } ], [ { op: "el.add", slide: "0", elements: [
            { type: "textbox", name: "PptcRipple", frame: { x: 11, y: 1, w: 1, h: 0.5 }, text: "mein" } ] } ]))
            .toMatchObject({ message: expect.stringContaining("is no arrival ring of pptc") })
        /*  appended: a packet the sequence shows  */
        await apply(deck, [ packet, { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "Paket" ] } ] } ])
        expect(await errorOf([ { op: "anim.explain", slide: "0", mode: "append", steps: [ { send: { el: "Paket", along: "Req" } } ] } ]))
            .toMatchObject({ message: expect.stringMatching(/steps\[0\]: 'Paket-[^']*' is animated otherwise in the sequence appended to \(an entrance\) -- an element that is sent is only ever sent/) })
        /*  a curve PowerPoint drew another way: no path pptc can follow  */
        await craftSlide(deck, 0, (xml) => xml.replace(/prst="curvedConnector\d"/, "prst=\"curvedConnector4\""))
        expect(await errorOf([ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Bogen" } } ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("is neither straight, elbow nor curved as pptc routes it") })
    })

    it("keeps a sent element only ever sent against the sequence appended to (an earlier apply and the same document)", async () => {
        const append = async (steps: unknown[]): Promise<{ code: string, message: string } | null> =>
            await errorOf([ { op: "anim.explain", slide: "0", mode: "append", steps } ])
        /*  the sequence only moved or highlighted the packet: no send of
            it appended (its entrance would hide it from the start)  */
        await apply(deck, [ packet, { op: "anim.explain", slide: "0", mode: "replace", steps: [ { move: { el: "Paket", to: { dx: 1 } } } ] } ])
        expect(await append([ { show: [ "DB" ] }, { send: { el: "Paket", along: "Req" } } ])).toMatchObject({ code: "E_SCHEMA",
            message: expect.stringMatching(/steps\[1\]: 'Paket-[^']*' is animated otherwise in the sequence appended to \(a motion path\) -- an element that is sent is only ever sent: send another element .*mode 'replace'/) })
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { highlight: { el: "Paket", style: "pulse" } } ] } ])
        expect(await append([ { send: { el: "Paket", along: "Req" } } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("in the sequence appended to (an emphasis)") })
        /*  the sequence sent it: sent again, never shown, hidden, moved,
            highlighted, dimmed or pulsed on arrival  */
        await apply(deck, [ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] } ])
        for (const step of [ { show: [ "Paket" ] }, { hide: [ "Paket" ] }, { move: { el: "Paket", to: { dx: 1 } } },
            { highlight: { el: "Paket", style: "pulse" } }, { dim: [ "Paket" ] } ])
            expect(await append([ { show: [ "DB" ] }, step ])).toMatchObject({ code: "E_SCHEMA",
                message: expect.stringMatching(/steps\[1\]: 'Paket-[^']*' is sent in the sequence appended to -- an element that is sent is only ever sent .*leave it out of '(show|hide|move|highlight|dim)'/) })
        expect(await append([ { send: { el: "Paket", along: "Query", arrive: "pulse" } } ])).toBeNull()
        /*  sent again: from Query's start (the server's right side, 7/2.5),
            the packet's frame where it is, the earlier send kept  */
        const main = (await animsOf(0)).main
        expect(short(main)).toEqual([ "click entrance:zoom Paket", "with path:lineRight Paket", "with exit:zoom Paket",
            "with entrance:appear PptcRipple", "with path:lineRight PptcRipple", "with emphasis:growShrink PptcRipple",
            "with exit:fade PptcRipple", "click entrance:zoom Paket", "with path:lineRight Paket", "with exit:zoom Paket",
            "with emphasis:flashBulb DB" ])
        expect(main[8]?.path).toBe(`M ${f(3, w)} ${f(0.35, h)} L ${f(6, w)} ${f(0.35, h)} L ${f(6, w)} ${f(1.85, h)} E`)
        expect(offOf(await slideDoc(deck, 0), "Paket")).toEqual({ x: 3.2, y: 2 })
        /*  so in one document  */
        expect(await errorOf([ { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] },
            { op: "anim.explain", slide: "0", mode: "append", steps: [ { show: [ "Paket" ] } ] } ]))
            .toMatchObject({ code: "E_SCHEMA", message: expect.stringContaining("is sent in the sequence appended to") })
        /*  another sequence's send does not count  */
        expect(await errorOf([ { op: "anim.explain", slide: "0", on: { click: "Knopf" }, mode: "append", steps: [ { show: [ "Paket" ] } ] } ]))
            .toBeNull()
    })

    it("sends a group -- a dot and its label -- as one packet from its centre", async () => {
        await apply(deck, [ { op: "el.add", slide: "0", elements: [
            { type: "shape", shape: "ellipse", name: "Punkt", frame: { x: 3.5, y: 2.0, w: 0.2, h: 0.2 }, fill: "accent2" },
            { type: "textbox", name: "Etikett", frame: { x: 3.75, y: 1.95, w: 0.9, h: 0.3 }, text: "GET /" } ] },
        { op: "el.group", slide: "0", els: [ "Punkt", "Etikett" ], name: "Paket" },
        { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Paket", along: "Req" } } ] } ])
        const main = (await animsOf(0)).main
        expect(short(main).slice(0, 3)).toEqual([ "click entrance:zoom Paket", "with path:lineRight Paket", "with exit:zoom Paket" ])
        /*  the group's box 3.5-4.65 x 1.95-2.25: its centre (4.075, 2.1)  */
        expect(main[1]?.path).toBe(`M ${f(-1.075, w)} ${f(0.4, h)} L ${f(0.925, w)} ${f(0.4, h)} E`)
        expect(await verifyFile(deck)).toEqual([])
    })

    it("warns when a packet's place covers text (W_ANIM_STATIC)", async () => {
        const warnings = await apply(deck, [ { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "roundRect", name: "Zettel",
            frame: { x: 1.1, y: 5.05, w: 1.5, h: 0.3 }, text: "x", fill: "accent2" } ] },
        { op: "anim.explain", slide: "0", mode: "replace", steps: [ { send: { el: "Zettel", along: "Req", arrive: "none" } } ] } ])
        expect(codes(warnings, "W_ANIM_STATIC").map((x) => x.message)).toEqual([ expect.stringMatching(/'Zettel' leaves by an exit effect but lies over the text of 'Text-/) ])
    })
})
