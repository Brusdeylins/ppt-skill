/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Unit: the transition writer against PowerPoint itself (the oracle).
**  Every slide scripts/dev/trans-gen.mjs had PowerPoint create -- one per
**  transition x option of the catalogue (Morph by object, word and
**  character among them), plus durations, advance after a time, with and
**  without a click -- is read into pptc's flat form and written back from
**  the catalogue's template: the transition must equal PowerPoint's byte
**  for byte. The state form (slide.fill `transition`) takes the same way
**  back through the planner; the catalogue answers unknown names with
**  the valid ones.
*/

import { describe, expect, it } from "vitest"
import { readFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import type { Document } from "@xmldom/xmldom"
import { plannedSpec, readTransition, readTransitionSpec, transitionNode, transitionXml, writeTransition } from "../../src/engine/transition.js"
import { findTransition, transitionOfEffect } from "../../src/core/anim/transitions.js"
import { TRANSITIONS } from "../../src/core/anim/transition-catalogue.js"
import { planTransition } from "../../src/core/ops/transition.js"
import type { Transition } from "../../src/schema/payloads.js"
import { NS_A, NS_P, parseXml, serializeXml } from "../../src/engine/xml.js"

const ORACLE = path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "fixtures", "anim", "transitions-oracle.json")
const oracle = JSON.parse(readFileSync(ORACLE, "utf8")) as { name: string, transition: string }[]

/**  a slide holding a transition (and a timing after it)  */
const slideWith = (transition: string, timing = ""): Document =>
    parseXml(`<p:sld xmlns:a="${NS_A}" xmlns:p="${NS_P}"><p:cSld><p:spTree/></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>`
        + `${transition}${timing}</p:sld>`)

/**  the transition of a slide as text  */
const transitionText = (slide: Document): string => {
    const xml = serializeXml(slide)
    const at = xml.indexOf("</p:clrMapOvr>") + "</p:clrMapOvr>".length
    return xml.slice(at).replace(/(<p:timing|<\/p:sld>)[\s\S]*$/, "")
}

describe("transition oracle (PowerPoint's own XML)", () => {
    it("holds every catalogue transition", () => {
        const templates = Object.values(TRANSITIONS).reduce((n, e) => n + Object.keys(e.options).length, 0)
        expect(templates).toBe(149)
        expect(oracle.length).toBeGreaterThanOrEqual(templates)
    })

    it.each(oracle.map((o) => [ o.name, o.transition ]))("%s: read and written back from the catalogue", (_name, xml) => {
        const slide = slideWith(xml)
        const node = transitionNode(slide)
        if (xml === "") {
            expect(node).toBeNull()
            return
        }
        const spec = readTransitionSpec(node as never)
        expect(spec).not.toBeNull()
        const read = spec as NonNullable<typeof spec>
        const ref = read.effect === "" ? null : transitionOfEffect(read.effect)
        if (read.effect !== "")
            expect(ref).not.toBeNull()
        const effect = ref?.template.effect ?? ""
        const fallback = ref?.template.fallback ?? null
        expect(transitionXml({ effect, fallback, dur: read.dur, click: read.click, after: read.after })).toBe(xml)
        /*  and once more through a slide's DOM  */
        const out = slideWith("")
        writeTransition(out, { kind: "set", type: ref?.type ?? "none", dir: ref?.dir ?? "", duration: read.dur === null ? null : read.dur / 1000,
            click: read.click, after: read.after === null ? null : read.after / 1000 })
        if (ref !== null)
            expect(transitionText(out)).toBe(xml)
    })

    it.each(oracle.filter((o) => o.transition !== "" && !/\bnone\b/.test(o.name)).map((o) => [ o.name, o.transition ]))(
        "%s: the state form plans back to the same XML", (_name, xml) => {
            const info = readTransition(slideWith(xml))
            expect(info).not.toBeNull()
            const out = slideWith("")
            writeTransition(out, planTransition(info as Transition))
            expect(transitionText(out)).toBe(xml)
        })
})

describe("transition writer", () => {
    it("places a new transition after the colour mapping, before the timing", () => {
        const slide = slideWith("", "<p:timing><p:tnLst/></p:timing>")
        writeTransition(slide, planTransition({ type: "push", dir: "left" }))
        expect(serializeXml(slide)).toContain("</p:clrMapOvr><p:transition spd=\"slow\"><p:push dir=\"r\"/></p:transition><p:timing>")
    })

    it("writes PowerPoint's speeds and durations", () => {
        const xml = (duration: number): string => transitionXml(plannedSpec(planTransition({ type: "fade", duration })))
        expect(xml(0.5)).toBe("<p:transition><p:fade/></p:transition>")
        expect(xml(0.75)).toBe("<p:transition spd=\"med\"><p:fade/></p:transition>")
        expect(xml(1)).toBe("<p:transition spd=\"slow\"><p:fade/></p:transition>")
        expect(xml(0.3)).toContain("<p:transition p14:dur=\"300\"><p:fade/></p:transition>")
        expect(xml(0.7)).toContain("<p:transition spd=\"med\" p14:dur=\"700\"><p:fade/></p:transition>")
    })

    it("takes the menu's duration and option by default", () => {
        expect(transitionXml(plannedSpec(planTransition({ type: "fade" })))).toContain("p14:dur=\"700\"")
        expect(readTransition(slideWith(transitionXml(plannedSpec(planTransition({ type: "fade" })))))).toEqual({ type: "fade", dir: "smoothly" })
        expect(readTransition(slideWith(transitionXml(plannedSpec(planTransition({ type: "morph", duration: 1 }))))))
            .toEqual({ type: "morph", by: "object", duration: 1 })
    })

    it("writes the advance", () => {
        const t = planTransition({ type: "none", advance: { after: 4 } })
        expect(transitionXml(plannedSpec(t))).toBe("<p:transition advTm=\"4000\"/>")
        expect(readTransition(slideWith(transitionXml(plannedSpec(t))))).toEqual({ type: "none", advance: { after: 4 } })
        expect(planTransition({ type: "none" })).toEqual({ kind: "none" })
        expect(transitionXml(plannedSpec(planTransition({ type: "wipe", advance: { click: false, after: 2.5 } }))))
            .toContain("advClick=\"0\" advTm=\"2500\"")
    })

    it("removes a transition, keeps its sound", () => {
        const sound = "<p:sndAc><p:stSnd><p:snd xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
            + "r:embed=\"rId2\" name=\"chime.wav\"/></p:stSnd></p:sndAc>"
        const plain = slideWith("<p:transition spd=\"slow\"><p:fade/></p:transition>")
        writeTransition(plain, { kind: "none" })
        expect(transitionNode(plain)).toBeNull()
        const noisy = slideWith(`<p:transition spd="slow"><p:fade/>${sound}</p:transition>`)
        writeTransition(noisy, planTransition({ type: "push", duration: 2 }))
        expect(transitionText(noisy)).toMatch(/<mc:Choice[^]*<p:push dir="u"\/><p:sndAc>[^]*<mc:Fallback>[^]*<p:push dir="u"\/><p:sndAc>/)
        expect(readTransition(noisy)).toEqual({ type: "push", dir: "bottom", duration: 2, sound: true })
        writeTransition(noisy, { kind: "none" })
        expect(transitionText(noisy)).toMatch(/^<p:transition><p:sndAc>/)
    })

    it("reads a transition the catalogue does not know", () => {
        expect(readTransition(slideWith("<p:transition><p:random/></p:transition>"))).toEqual({ type: "unknown", duration: 0.5,
            effect: "p:random" })
    })
})

describe("transition catalogue", () => {
    it("names the valid transitions and options", () => {
        expect(findTransition("swoosh", undefined)).toMatch(/^unknown transition 'swoosh' -- valid: .*fade.*morph.*push/)
        expect(findTransition("push", "diagonal")).toBe("transition 'push' has no dir 'diagonal' -- valid: top, right, left, bottom")
        expect(findTransition("morph", "line")).toMatch(/has no by 'line' -- valid: object, word, char/)
        expect(findTransition("dissolve", "left")).toBe("transition 'dissolve' takes no 'dir'")
        expect(() => planTransition({ type: "push", by: "word" })).toThrow(/takes no 'by'/)
        expect(() => planTransition({ type: "morph", dir: "left" })).toThrow(/takes 'by'/)
    })

    it("has Morph in PowerPoint's form", () => {
        expect(transitionXml(plannedSpec(planTransition({ type: "morph", by: "word", duration: 1 }))))
            .toBe("<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice "
                + "xmlns:p159=\"http://schemas.microsoft.com/office/powerpoint/2015/09/main\" Requires=\"p159\"><p:transition spd=\"slow\">"
                + "<p159:morph option=\"byWord\"/></p:transition></mc:Choice><mc:Fallback><p:transition spd=\"slow\"><p:fade/></p:transition>"
                + "</mc:Fallback></mc:AlternateContent>")
    })
})
