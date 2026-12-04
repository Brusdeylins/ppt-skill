/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/anim-state: a slide's animations as `state` shows them -- the
**  flat effect lists of engine/timing in the form anim.set takes (the
**  round trip): targets by element address (a group's child by its
**  path), paragraph and chart parts, times in seconds, the fields at
**  their default left out, one effect per paragraph of a text folded
**  back into `paragraph: "each"`, one per paragraph of a range (the
**  others with the first) into `paragraph: [first, last]`; a motion
**  path at one speed reads `ease: "linear"` (smooth -- the catalogue's
**  own -- and another smoothing PowerPoint wrote read as the default).
*/

import type { Document, Element } from "@xmldom/xmldom"
import type { AnimStepInfo, SlideAnimations } from "../core/model.js"
import type { AnimTarget, ElementAddress } from "../schema/payloads.js"
import { effectParams, templateBody } from "../core/anim/effects.js"
import { readTiming, type ReadEffect } from "./timing.js"
import { NS_A, NS_P, childOf, childrenOf, elements, firstElement, paragraphText, parseXml } from "./xml.js"

/**  the animation types by preset class  */
const TYPE_OF: Readonly<Record<string, string>> = { entr: "entrance", emph: "emphasis", exit: "exit", path: "path" }

/**  a template's default colour, amount and path, read from its XML  */
const defaults = (effect: ReadEffect): { color: string | null, amount: number | null, path: string | null } => {
    const spec = effect.spec
    if (spec === null)
        return { color: null, amount: null, path: null }
    const doc = parseXml(`<p:par xmlns:p="${NS_P}" xmlns:a="${NS_A}"><p:cTn>${templateBody(spec.ref.template)}</p:cTn></p:par>`)
    const holder = doc.documentElement as Element
    const to = childrenOf(childOf(elements(holder, "p:animClr")[0] ?? null, [ "p:to" ]))[0]
    const motion = firstElement(holder, "p:animMotion")
    const scale = elements(holder, "p:animScale").flatMap((el) => childrenOf(el, [ "p:by" ]))[0]
    const rot = elements(holder, "p:animRot").find((el) => el.hasAttribute("by"))
    const opacity = elements(holder, "p:set").find((el) => elements(el, "p:attrName").some((a) => a.textContent === "style.opacity"))
    const amount = scale !== undefined ? Number(scale.getAttribute("x")) / 1000 : rot !== undefined ? Number(rot.getAttribute("by")) / 60000
        : opacity !== undefined ? Math.round((1 - Number(elements(opacity, "p:strVal")[0]?.getAttribute("val") ?? "1")) * 100000) / 1000 : null
    return { color: to?.getAttribute("val") ?? null, amount, path: motion?.getAttribute("path") ?? null }
}

/**  seconds of milliseconds  */
const seconds = (ms: number): number => Math.round(ms) / 1000

/**  one effect as anim.set takes it, null when its target names no shape  */
const stepOf = (effect: ReadEffect, addressOf: (spid: string) => ElementAddress | null): AnimStepInfo | null => {
    const target = effect.target
    const el = target === null ? null : addressOf(target.spid)
    if (target === null || el === null)
        return null
    const part = target.part
    const address: AnimTarget = part === null || part.kind === "bg" ? el
        : part.kind === "para" ? { el, paragraph: part.st === part.end ? part.st : [ part.st, part.end ] }
            : part.step === "series" && part.series >= 0 ? { el, series: part.series }
                : part.step === "category" && part.category >= 0 ? { el, category: part.category } : el
    const spec = effect.spec
    if (spec === null)
        return { target: address, type: TYPE_OF[effect.cls] ?? effect.cls, effect: "unknown", start: effect.start,
            preset: { class: effect.cls, id: effect.presetId, subtype: effect.presetSubtype } }
    const ref = spec.ref
    const params = effectParams(ref)
    const base = defaults(effect)
    const repeat = spec.repeat === null ? null : spec.repeat === "indefinite" ? "indefinite" : Number(spec.repeat) / 1000
    return {
        target: address, type: ref.type, effect: ref.effect, ...ref.dir !== "" && { dir: ref.dir }, start: spec.start,
        ...params.duration && spec.duration !== null && { duration: seconds(spec.duration) },
        ...spec.delay > 0 && { delay: seconds(spec.delay) },
        ...repeat !== null && (repeat === "indefinite" || Number.isFinite(repeat)) && { repeat },
        ...spec.rewind && { rewind: true },
        ...spec.autoRev && { autoReverse: true },
        ...params.color && spec.color !== null && spec.color !== base.color && { color: spec.color },
        ...params.amount !== null && spec.amount !== null && spec.amount !== base.amount && { amount: spec.amount },
        ...params.path && spec.path !== null && spec.path !== base.path && { path: spec.path },
        /*  a motion path at one speed (the catalogue's are smooth)  */
        ...params.path && spec.ease === "linear" && ref.template.attrs.accel !== undefined && { ease: "linear" as const }
    }
}

/**  the indices of the paragraphs with text of a shape  */
const textParagraphs = (shape: Element | null): number[] =>
    childrenOf(firstElement(shape ?? parseXml("<x/>").documentElement as Element, "p:txBody"), [ "a:p" ])
        .flatMap((p, i) => paragraphText(p).trim() === "" ? [] : [ i ])

/**  the steps of one sequence: effects with one paragraph each, of one
     build group, the second on starting on click, covering every
     paragraph with text of their shape alike, fold back into one step
     with `paragraph: "each"`; effects alike on paragraphs one after the
     other, the second on with the first, into one step with the range  */
const sequenceSteps = (effects: ReadEffect[], addressOf: (spid: string) => ElementAddress | null,
    shapeOf: (spid: string) => Element | null): AnimStepInfo[] => {
    const out: AnimStepInfo[] = []
    for (let i = 0; i < effects.length; i++) {
        const first = effects[i] as ReadEffect
        const step = stepOf(first, addressOf)
        if (step === null)
            continue
        const part = first.target?.part ?? null
        if (part?.kind === "para" && part.st === part.end && first.spec !== null && first.target !== null) {
            const paras = textParagraphs(shapeOf(first.target.spid))
            const run = effects.slice(i, i + paras.length)
            const same = (e: ReadEffect, n: number): boolean => {
                const p = e.target?.part
                if (e.spec === null || p?.kind !== "para" || p.st !== paras[n] || p.end !== paras[n] || e.target?.spid !== first.target?.spid
                    || e.spec.grpId !== first.spec?.grpId || (n > 0 && e.start !== "click"))
                    return false
                const a = stepOf(e, addressOf)
                return a !== null && JSON.stringify({ ...a, target: null, start: null }) === JSON.stringify({ ...step, target: null, start: null })
            }
            if (paras.length > 1 && run.length === paras.length && run.every(same)) {
                out.push({ ...step, target: { el: (step.target as { el: ElementAddress }).el, paragraph: "each" } })
                i += paras.length - 1
                continue
            }
            /*  a range: the next paragraphs, each with the first  */
            let n = i + 1
            for (; n < effects.length; n++) {
                const e = effects[n] as ReadEffect
                const p = e.target?.part
                const a = e.spec === null ? null : stepOf(e, addressOf)
                if (p?.kind !== "para" || p.st !== part.st + (n - i) || p.end !== p.st || e.target?.spid !== first.target.spid
                    || e.spec?.grpId !== first.spec.grpId || e.start !== "with" || a === null
                    || JSON.stringify({ ...a, target: null, start: null }) !== JSON.stringify({ ...step, target: null, start: null }))
                    break
            }
            if (n - i > 1) {
                out.push({ ...step, target: { el: (step.target as { el: ElementAddress }).el, paragraph: [ part.st, part.st + n - i - 1 ] } })
                i = n - 1
                continue
            }
        }
        out.push(step)
    }
    return out
}

/**
 *  The animations of a slide as `state` shows them.
 *
 *  @param slide - the slide DOM
 *  @param addressOf - the address of the element of a shape id (its name,
 *                     a group's child by its path), null when none
 *  @returns the main sequence and the triggers, null when the slide has
 *           no effects
 */
export const slideAnimations = (slide: Document, addressOf: (spid: string) => ElementAddress | null): SlideAnimations | null => {
    const read = readTiming(slide)
    if (read.main.length === 0 && read.triggers.length === 0)
        return null
    const shapes = new Map<string, Element>()
    for (const cNvPr of elements(slide, "p:cNvPr").reverse())
        shapes.set(cNvPr.getAttribute("id") ?? "", cNvPr.parentNode?.parentNode as Element)
    const shapeOf = (spid: string): Element | null => shapes.get(spid) ?? null
    return {
        main: sequenceSteps(read.main, addressOf, shapeOf),
        triggers: read.triggers.flatMap((t) => {
            const click = addressOf(t.spid)
            return click === null ? [] : [ { click, steps: sequenceSteps(t.effects, addressOf, shapeOf) } ]
        })
    }
}
