/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Unit: the timing writer against PowerPoint itself (the oracle). Every
**  slide scripts/dev/anim-gen.mjs had PowerPoint create -- one per effect
**  x option of the catalogue, plus starts (click, with, after), durations,
**  repeats, rewind, auto-reverse, amounts and paragraph builds -- is read
**  into the flat effect list and written back from scratch: the timing
**  must equal PowerPoint's byte for byte (after one serializer). Plus the
**  writer's own cases PowerPoint's scripting cannot create: delays,
**  appends to an existing timing, interactive sequences, chart builds.
*/

import { describe, expect, it } from "vitest"
import { readFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import type { Document, Element } from "@xmldom/xmldom"
import { appendEffects, readTiming, timingOf, type EffectSpec } from "../../src/engine/timing.js"
import { findEffect, effectNames, effectOfPreset, type EffectRef } from "../../src/core/anim/effects.js"
import { CATALOGUE } from "../../src/core/anim/catalogue.js"
import { NS_A, NS_P, parseXml, serializeElement } from "../../src/engine/xml.js"

const ORACLE = path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "fixtures", "anim", "oracle.json")

/*  PowerPoint scales a duration in floating point: an exact half
    millisecond may round either way (bounce at 1.75 s)  */
const HALF_MS = [ "bounce [{\"trigger\":\"on page click\",\"duration\":1.75}]" ]

/**  a slide holding a timing  */
const slideWith = (timing: string): Document =>
    parseXml(`<p:sld xmlns:a="${NS_A}" xmlns:p="${NS_P}"><p:cSld><p:spTree/></p:cSld>${timing}</p:sld>`)

/**  a slide's timing as text, namespace declarations left out  */
const timingText = (slide: Document): string =>
    serializeElement(timingOf(slide) as Element).replace(/ xmlns:\w+="[^"]*"/g, "")

/**  write the read effects of a slide back onto an empty one  */
const rewrite = (source: Document): Document => {
    const read = readTiming(source)
    const out = slideWith("")
    appendEffects(out, { kind: "main" }, read.main.map((e) => ({ spec: e.spec as EffectSpec, group: 0 })))
    for (const t of read.triggers)
        appendEffects(out, { kind: "trigger", spid: t.spid }, t.effects.map((e) => ({ spec: e.spec as EffectSpec, group: 0 })))
    return out
}

/**  an effect spec of a catalogue effect on a shape  */
const spec = (ref: EffectRef | string, spid: string, start: EffectSpec["start"], extra: Partial<EffectSpec> = {}): EffectSpec => {
    if (typeof ref === "string")
        throw new Error(ref)
    return { ref, target: { spid, part: null }, start, delay: 0, duration: null, repeat: null, autoRev: false, rewind: false,
        color: null, amount: null, path: null, grpId: null, build: null, ...extra }
}

describe("timing oracle (PowerPoint's own XML)", () => {
    const oracle = JSON.parse(readFileSync(ORACLE, "utf8")) as { name: string, timing: string }[]

    it("covers every effect x option of the catalogue", () => {
        const presets = new Set<string>()
        for (const o of oracle)
            for (const e of readTiming(slideWith(o.timing)).main)
                presets.add(`${e.cls}|${e.presetId}|${e.presetSubtype}`)
        const missing: string[] = []
        for (const [ type, effects ] of Object.entries(CATALOGUE))
            for (const [ name, entry ] of Object.entries(effects))
                for (const [ dir, t ] of Object.entries(entry.options))
                    if (!presets.has(`${({ entrance: "entr", emphasis: "emph", exit: "exit", path: "path" } as Record<string, string>)[type]}|${t.id}|${t.sub}`))
                        missing.push(`${type} ${name} ${dir}`)
        expect(missing).toEqual([])
        expect(oracle.length).toBeGreaterThan(300)
    })

    it("reads every effect PowerPoint wrote back to the catalogue", () => {
        const unknown = oracle.flatMap((o) => readTiming(slideWith(o.timing)).main.filter((e) => e.spec === null)
            .map((e) => `${o.name}: ${e.cls}/${e.presetId}/${e.presetSubtype}`))
        expect(unknown).toEqual([])
    })

    it("holds Grow/Shrink sizes and 'after previous' effects following longer ones (1.3 phase 5)", () => {
        const specs = (prefix: string): { amount: number | null }[] => {
            const o = oracle.find((x) => x.name.startsWith(prefix))
            expect(o, prefix).toBeDefined()
            return readTiming(slideWith((o as { timing: string }).timing)).main.map((e) => ({ amount: e.spec?.amount ?? null }))
        }
        expect([ 8, 9, 10 ].map((n) => specs(`gen-05.pptx#${n} grow shrink`)[0]?.amount)).toEqual([ 200, 50, 400 ])
        for (const n of [ 11, 12, 13, 14 ])
            expect(specs(`gen-05.pptx#${n} `).length).toBeGreaterThan(1)
    })

    it("writes every timing back byte for byte", () => {
        const differ: string[] = []
        for (const o of oracle) {
            const want = timingText(slideWith(o.timing))
            const got = timingText(rewrite(slideWith(o.timing)))
            if (got === want)
                continue
            /*  a known floating-point half: only durations and delays differ, by 1 ms  */
            const numbers = (s: string): string[] => s.split(/(?<=(?:dur|delay)=")(\d+)/)
            const a = numbers(want)
            const b = numbers(got)
            const half = HALF_MS.some((n) => o.name.endsWith(n)) && a.length === b.length
                && a.every((part, i) => i % 2 === 0 ? part === b[i] : Math.abs(Number(part) - Number(b[i])) <= 1)
            if (!half)
                differ.push(o.name)
        }
        expect(differ).toEqual([])
    })
})

describe("timing writer", () => {
    const fade = findEffect("entrance", "fade", undefined)
    const fly = findEffect("entrance", "fly", "left")
    const spin = findEffect("emphasis", "spin", undefined)

    it("knows each effect by name and by preset, and lists the valid values of an unknown one", () => {
        expect(effectNames("entrance")).toContain("fly")
        const ref = findEffect("exit", "wipe", "left") as EffectRef
        expect(effectOfPreset("exit", ref.template.id, ref.template.sub)?.dir).toBe("left")
        expect(findEffect("entrance", "nope", undefined)).toMatch(/valid: .*fade/)
        expect(findEffect("entrance", "fly", "sideways")).toMatch(/valid: top, right, bottom, left/)
        expect(findEffect("entrance", "fade", "left")).toMatch(/takes no 'dir'/)
        expect(findEffect("entrance", "spin", undefined)).toMatch(/it is a emphasis effect/)
    })

    it("writes a motion path smooth (PowerPoint's own: accel and decel 50 %) or linear, and reads it back", () => {
        const line = findEffect("path", "lineRight", undefined)
        const slide = slideWith("")
        appendEffects(slide, { kind: "main" }, [
            { spec: spec(line, "2", "click"), group: 1 },
            { spec: spec(line, "2", "click", { ease: "linear" }), group: 2 },
            { spec: spec(line, "2", "click", { ease: "smooth" }), group: 3 }
        ])
        const nodes = [ ...timingText(slide).matchAll(/<p:cTn id="\d+" presetID="63" [^>]*>/g) ].map((m) => m[0])
        expect(nodes.map((n) => [ n.includes("accel=\"50000\""), n.includes("decel=\"50000\"") ]))
            .toEqual([ [ true, true ], [ false, false ], [ true, true ] ])
        expect(readTiming(slide).main.map((e) => e.spec?.ease)).toEqual([ "smooth", "linear", "smooth" ])
        /*  another smoothing reads as none of the two  */
        const other = slideWith(timingText(slide).replace("accel=\"50000\" decel=\"50000\"", "accel=\"30000\""))
        expect(readTiming(other).main.map((e) => e.spec?.ease)).toEqual([ undefined, "linear", "smooth" ])
    })

    it("delays an effect and starts the next one after its end", () => {
        const slide = slideWith("")
        appendEffects(slide, { kind: "main" }, [
            { spec: spec(fade, "2", "click", { delay: 250 }), group: 1 },
            { spec: spec(fly, "3", "after", { duration: 1000 }), group: 2 }
        ])
        const xml = timingText(slide)
        /*  the second time group waits for 250 + 500 ms  */
        expect(xml).toContain("<p:cTn id=\"8\" fill=\"hold\"><p:stCondLst><p:cond delay=\"750\"/>")
        expect(xml).toContain("presetID=\"10\" presetClass=\"entr\" presetSubtype=\"0\" fill=\"hold\" grpId=\"0\" nodeType=\"clickEffect\"><p:stCondLst><p:cond delay=\"250\"/>")
        expect(xml).toContain("nodeType=\"afterEffect\"")
        const read = readTiming(slide).main.map((e) => e.spec)
        expect(read.map((s) => [ s?.ref.effect, s?.start, s?.delay, s?.duration ])).toEqual([ [ "fade", "click", 250, 500 ],
            [ "fly", "after", 0, 1000 ] ])
    })

    it("appends after an existing timing without changing it", () => {
        const slide = slideWith("")
        appendEffects(slide, { kind: "main" }, [ { spec: spec(fade, "2", "click"), group: 1 } ])
        const before = timingText(slide).replace(/<\/p:childTnLst><\/p:cTn><p:prevCondLst>[\s\S]*$/, "")
        appendEffects(slide, { kind: "main" }, [ { spec: spec(spin, "2", "with", { repeat: "2000" }), group: 1 },
            { spec: spec(fade, "3", "click"), group: 2 } ])
        const after = timingText(slide)
        /*  the first click group stays as it was; spin joins its time
            group, a new click group follows; the second effect on shape 2
            takes the next build group  */
        expect(after.startsWith(before.slice(0, before.indexOf("</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>")))).toBe(true)
        const read = readTiming(slide).main
        expect(read.map((e) => [ e.spec?.ref.effect, e.start, e.spec?.grpId ])).toEqual([ [ "fade", "click", 0 ], [ "spin", "with", 1 ],
            [ "fade", "click", 0 ] ])
        const ids = [ ...after.matchAll(/<p:cTn id="(\d+)"/g) ].map((m) => m[1])
        expect(new Set(ids).size).toBe(ids.length)
        expect(after).toContain("<p:bldP spid=\"2\" grpId=\"1\" animBg=\"1\"/>")
    })

    it("writes an interactive sequence started by a click on its trigger shape", () => {
        const slide = slideWith("")
        appendEffects(slide, { kind: "main" }, [ { spec: spec(fade, "2", "click"), group: 1 } ])
        appendEffects(slide, { kind: "trigger", spid: "4" }, [ { spec: spec(fly, "3", "click"), group: 1 },
            { spec: spec(fade, "5", "click"), group: 2 } ])
        const xml = timingText(slide)
        expect(xml).toContain("nodeType=\"interactiveSeq\"><p:stCondLst><p:cond evt=\"onClick\" delay=\"0\"><p:tgtEl><p:spTgt spid=\"4\"/>")
        expect(xml).toContain("<p:nextCondLst><p:cond evt=\"onClick\" delay=\"0\"><p:tgtEl><p:spTgt spid=\"4\"/>")
        const read = readTiming(slide)
        expect(read.main).toHaveLength(1)
        expect(read.triggers.map((t) => [ t.spid, t.effects.map((e) => e.spec?.ref.effect) ])).toEqual([ [ "4", [ "fly", "fade" ] ] ])
        /*  the main sequence stays before the interactive one when added later  */
        const slide2 = slideWith("")
        appendEffects(slide2, { kind: "trigger", spid: "4" }, [ { spec: spec(fly, "3", "click"), group: 1 } ])
        appendEffects(slide2, { kind: "main" }, [ { spec: spec(fade, "2", "click"), group: 1 } ])
        expect(timingText(slide2).indexOf("mainSeq")).toBeLessThan(timingText(slide2).indexOf("interactiveSeq"))
    })

    it("builds paragraphs and chart series with their build entries", () => {
        const slide = slideWith("")
        appendEffects(slide, { kind: "main" }, [
            { spec: { ...spec(fade, "2", "click"), target: { spid: "2", part: { kind: "para", st: 0, end: 0 } } }, group: 1 },
            { spec: { ...spec(fade, "2", "click"), target: { spid: "2", part: { kind: "para", st: 1, end: 1 } } }, group: 1 },
            { spec: { ...spec(fade, "7", "click"), target: { spid: "7", part: { kind: "chart", series: 0, category: -4, step: "series" } } },
                group: 2 }
        ])
        const xml = timingText(slide)
        expect(xml).toContain("<p:spTgt spid=\"2\"><p:txEl><p:pRg st=\"1\" end=\"1\"/></p:txEl></p:spTgt>")
        expect(xml).toContain("<p:bldP spid=\"2\" grpId=\"0\" build=\"p\"/>")
        expect(xml).toContain("<a:chart seriesIdx=\"0\" categoryIdx=\"-4\" bldStep=\"series\"/>")
        expect(xml).toContain("<p:bldGraphic spid=\"7\" grpId=\"0\"><p:bldSub><a:bldChart bld=\"series\" animBg=\"0\"/></p:bldSub></p:bldGraphic>")
        expect(xml.match(/<p:bldP /g)).toHaveLength(1)
    })

    it("sets colour, amount, path and rewind", () => {
        const slide = slideWith("")
        const fill = findEffect("emphasis", "changeFillColor", undefined)
        const grow = findEffect("emphasis", "growShrink", undefined)
        const line = findEffect("path", "lineRight", undefined)
        appendEffects(slide, { kind: "main" }, [
            { spec: spec(fill, "2", "click", { color: "FF0000" }), group: 1 },
            { spec: spec(grow, "2", "click", { amount: 120 }), group: 2 },
            { spec: spec(line, "2", "click", { path: "M 0 0 L 0.5 0.1 E" }), group: 3 },
            { spec: spec(fade, "3", "click", { rewind: true, autoRev: true }), group: 4 }
        ])
        const xml = timingText(slide)
        expect(xml).toContain("<p:to><a:srgbClr val=\"FF0000\"/></p:to>")
        expect(xml).toContain("<p:by x=\"120000\" y=\"120000\"/>")
        expect(xml).toContain("path=\"M 0 0 L 0.5 0.1 E\"")
        expect(xml).toContain("autoRev=\"1\" fill=\"remove\"")
        const read = readTiming(slide).main.map((e) => e.spec)
        expect(read.map((s) => [ s?.color, s?.amount, s?.path, s?.rewind, s?.autoRev ])).toEqual([
            [ "FF0000", null, null, false, false ], [ null, 120, null, false, false ], [ null, null, "M 0 0 L 0.5 0.1 E", false, false ],
            [ null, null, null, true, true ] ])
    })
})
