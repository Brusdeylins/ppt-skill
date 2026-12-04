/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/anim-seq: a slide's animation sequences as the document
**  leaves them so far -- the elements an animation op names, resolved;
**  the effects of each sequence (the input's, the cleared ones out, the
**  planned ones in), with where a motion path leaves its element and
**  whether a transparency dims it; the planned effects dropped with the
**  elements an op removes. The animation ops, anim.explain and its ring
**  helpers, el.rm, slide.fill and slide.morph read them here.
*/

import { PptcError } from "../../infra/errors.js"
import type { ElementAddress } from "../../schema/payloads.js"
import { findEffect, templateBody } from "../anim/effects.js"
import { elementKey, keyWithin, type AnimElement, type AnimPart, type PlanContext, type PlannedAnim, type PlannedAnimSeq,
    type PlannedAnimStep, type PlannedElement, type SlidePlanEntry, type SlideStep } from "./registry.js"
import { addressPath, editableShapes, resolveElement, type Found } from "./address.js"

/**  an element an animation names, resolved  */
export interface AnimResolved {
    el: AnimElement
    /**  the shape as read (an existing element), null for a planned one  */
    found: Found | null
    label: string
}

/**  resolve an element address of an animation op  */
export const resolveAnim = (ctx: PlanContext, entry: SlidePlanEntry, address: ElementAddress): AnimResolved => {
    const hit = resolveElement(entry, editableShapes(ctx, entry), address)
    return hit.kind === "planned" ? { el: hit.element, found: null, label: hit.element.name ?? hit.element.spec.type }
        : { el: hit.found.key, found: hit.found, label: hit.found.label }
}

/**  what an explainer's motion along a connector is, as messages say it  */
const GUIDED: Readonly<Record<string, string>> = { along: "move", send: "send", ripple: "arrival ring" }

/**
 *  Drop the planned effects of an element an el.rm removes (and of the
 *  elements in it), and the sequences it triggers: the engine removes the
 *  existing ones with the element. The arrival of a send (its ring, its
 *  pulse) goes with the packet's effects. A connector an explainer's
 *  move or live send follows stays: the engine draws the path from it.
 *  An arrival ring whose element goes rings at the connector's end point
 *  instead (as at an end glued to nothing).
 *
 *  @param entry - the plan entry
 *  @param gone - whether an element is removed: an existing one by key,
 *                or a planned one
 *  @throws PptcError E_SCHEMA when the element is the connector of a move
 *          or a send planned on the slide
 */
export const dropAnimsOf = (entry: SlidePlanEntry, gone: (el: AnimElement) => boolean): void => {
    const goes = (st: PlannedAnimStep): boolean => gone(st.target) || (st.of !== undefined && gone(st.of))
    for (const anim of entry.anims)
        for (const step of anim.action === "add" ? anim.steps : []) {
            const motion = step.motion
            if (motion !== undefined && motion.kind !== "by" && motion.kind !== "to" && gone(motion.connector) && !goes(step))
                throw new PptcError("E_SCHEMA", `connector '${motion.label}' guides the ${GUIDED[motion.kind] ?? "move"} of '${step.label}' `
                    + "an anim.explain planned -- remove that step first (anim.explain again, mode replace), or keep the connector")
        }
    entry.steps = entry.steps.flatMap((s): SlideStep[] => {
        if (s.kind !== "anim")
            return [ s ]
        const anim: PlannedAnim = s.anim
        if (anim.seq !== null && anim.seq.kind === "trigger" && gone(anim.seq.el))
            return []
        if (anim.action === "clear")
            return anim.target !== null && gone(anim.target) ? [] : [ s ]
        const steps = anim.steps.filter((st) => !goes(st)).map((st): PlannedAnimStep =>
            st.motion?.kind === "ripple" && st.motion.target !== null && gone(st.motion.target)
                ? { ...st, motion: { ...st.motion, target: null } } : st)
        return steps.length === 0 ? [] : [ { ...s, anim: { ...anim, steps } } ]
    })
}

/**
 *  Whether an element is removed by a key or planned element: the key
 *  itself or an element in it.
 *
 *  @param keys - the removed keys
 *  @param planned - the removed planned elements
 *  @returns the predicate
 */
export const removedBy = (keys: string[], planned: PlannedElement[]) => (el: AnimElement): boolean =>
    typeof el === "string" ? keys.some((k) => keyWithin(el, k)) : planned.includes(el)

/**  one effect of a sequence as the document leaves the slide's
     animations so far: its sequence (`main`, the trigger element), its
     element, the part of it (one paragraph -- `each`: the paragraphs a
     planned step builds as its text is written; null: the whole
     element), its type, catalogue effect and start, its element's
     address as messages show it  */
export interface SeqEffect {
    seq: AnimElement | "main"
    el: AnimElement
    part: { paragraph: number | "each" } | { series: number } | { category: number } | null
    type: string
    effect: string
    start: "click" | "with" | "after"
    label: string
    /**  where a motion path leaves its element (absent: it is none, or it
         plays back -- `rewind`)  */
    move?: MoveEnd
    /**  a transparency emphasis: whether it dims its element (an amount
         above 0) or makes it opaque again (0)  */
    dim?: boolean
    /**  an effect of the slide's input: its position among its element's
         effects of its sequence there (0-based)  */
    input?: number
}

/**  where a motion path leaves its element: the end of its path, an
     offset from the element's place in fractions of the slide (motion
     paths are relative to that place); `drawn` for a move of an
     anim.explain of the document (the engine draws it and continues
     from its end); `unknown` with the reason when its path is none
     pptc can follow  */
export type MoveEnd = { x: number, y: number } | "drawn" | { unknown: string }

/**  a number of a motion path (PowerPoint writes exponents, `1.2E-6`)  */
const PATH_NUMBER = /^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/

/**
 *  The start and end of a motion path of absolute lines and cubic curves
 *  (`M x y L x y C x1 y1 x2 y2 x y ... E`), as pptc writes its moves --
 *  along a curved connector too -- and PowerPoint its line paths: a
 *  curve ends at its last point.
 *
 *  @param path - the path
 *  @returns its first and last point, or why it is not followed (relative
 *           or closed paths, another command)
 */
const polylineEnds = (path: string): { start: { x: number, y: number }, end: { x: number, y: number } } | string => {
    const tokens = path.trim().split(/\s+/)
    if (tokens.at(-1) === "E")
        tokens.pop()
    const points: { x: number, y: number }[] = []
    for (let i = 0; i < tokens.length;) {
        const cmd = tokens[i] ?? ""
        const pairs = cmd === "C" ? 3 : 1
        if (cmd !== (i === 0 ? "M" : "L") && (i === 0 || cmd !== "C"))
            return cmd === "c" ? "a relative curve" : `the command '${cmd}' (pptc follows absolute lines and curves: M, L, C, E)`
        const values = tokens.slice(i + 1, i + 1 + 2 * pairs)
        if (values.length < 2 * pairs || values.some((v) => !PATH_NUMBER.test(v)))
            return "a malformed path"
        points.push({ x: Number(values.at(-2)), y: Number(values.at(-1)) })
        i += 1 + 2 * pairs
    }
    const [ start, end ] = [ points[0], points.at(-1) ]
    return start === undefined || end === undefined ? "an empty path" : { start, end }
}

/**
 *  Where a motion path effect leaves its element.
 *
 *  @param step - the effect: its catalogue effect and option, its path
 *                (absent or null: the effect's own), whether it plays
 *                back (`rewind`) or reverses (`autoReverse`)
 *  @returns the end, undefined when it leaves the element where it was
 */
const moveEnd = (step: { effect: string, dir: string, path: string | null, rewind: boolean, autoReverse: boolean }): MoveEnd | undefined => {
    if (step.rewind)
        return undefined
    const ref = findEffect("path", step.effect, step.dir === "" ? undefined : step.dir)
    const path = step.path ?? (typeof ref === "string" ? null : /<p:animMotion [^>]*path="([^"]*)"/.exec(templateBody(ref.template))?.[1] ?? null)
    if (path === null)
        return { unknown: "a motion path pptc does not know" }
    const ends = polylineEnds(path)
    if (typeof ends === "string")
        return { unknown: `${ends} in its motion path` }
    return step.autoReverse ? ends.start : ends.end
}

/**  the paragraphs of a range  */
const range = (first: number, last: number): number[] => Array.from({ length: last - first + 1 }, (_, k) => first + k)

/**
 *  The effects one step stands for, as PowerPoint plays them: one per
 *  paragraph of a range (the others with the first), one per paragraph
 *  with text of `each` (the others on click) -- of a planned `each` one,
 *  it builds the paragraphs the text has when it is written.
 *
 *  @param effect - the step as one effect (its part as the step gives it)
 *  @param part - the step's part
 *  @param text - the paragraphs of an existing element as read, null
 *                for a planned step (or an unknown text)
 *  @returns the effects
 */
const effectsOf = (effect: Omit<SeqEffect, "part">, part: AnimPart | null, text: string[] | null): SeqEffect[] => {
    if (part === null || !("paragraph" in part))
        return [ { ...effect, part } ]
    const p = part.paragraph
    if (typeof p === "number")
        return [ { ...effect, part: { paragraph: p } } ]
    if (Array.isArray(p))
        return range(p[0], p[1]).map((n, k) => ({ ...effect, part: { paragraph: n }, start: k === 0 ? effect.start : "with" }))
    if (text === null)
        return [ { ...effect, part: { paragraph: "each" } } ]
    return text.flatMap((t, n) => t.trim() === "" ? [] : [ n ])
        .map((n, k) => ({ ...effect, part: { paragraph: n }, start: k === 0 ? effect.start : "click" }))
}

/**  the effects of a slide's input, in sequence order: the main
     sequence's, then each trigger's  */
const inputEffects = (ctx: PlanContext, entry: SlidePlanEntry, found: Map<string, Found>): SeqEffect[] => {
    const source = entry.source
    const anims = source.kind === "self" ? ctx.deck.slides.find((s) => s.part === source.part)?.animations : undefined
    if (anims === undefined)
        return []
    const sequences = [ { seq: "main" as const, steps: anims.main },
        ...anims.triggers.map((t) => ({ seq: elementKey(addressPath(t.click)), steps: t.steps })) ]
    const positions = new Map<string, number>()
    const position = (e: SeqEffect): SeqEffect => {
        const key = `${String(e.seq)}\u0000${String(e.el)}`
        const n = positions.get(key) ?? 0
        positions.set(key, n + 1)
        return { ...e, input: n }
    }
    return sequences.flatMap(({ seq, steps }) => steps.flatMap((step): SeqEffect[] => {
        const target = step.target
        const el = elementKey(addressPath(typeof target === "string" || Array.isArray(target) ? target : target.el))
        const part: AnimPart | null = typeof target === "string" || Array.isArray(target) ? null : "paragraph" in target
            ? { paragraph: target.paragraph } : "series" in target ? { series: target.series } : { category: target.category }
        const text = found.get(el)?.shape.text ?? null
        const move = step.type === "path" && part === null ? moveEnd({ effect: step.effect, dir: step.dir ?? "", path: step.path ?? null,
            rewind: step.rewind === true, autoReverse: step.autoReverse === true }) : undefined
        const dim = step.type === "emphasis" && step.effect === "transparency" && part === null ? (step.amount ?? 50) > 0 : undefined
        return effectsOf({ seq, el, type: step.type, effect: step.effect, start: step.start, label: found.get(el)?.label ?? el,
            ...move !== undefined && { move }, ...dim !== undefined && { dim } }, part, text === null ? null : text.split("\n")).map(position)
    }))
}

/**
 *  The effects of a slide's sequences as the document leaves them so
 *  far: the input's (those of removed elements gone, the sequences of
 *  removed triggers along), the cleared ones out, the planned ones in --
 *  each sequence in its order.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param found - the slide's existing elements by key
 *  @returns the effects, one per paragraph a step animates
 */
export const sequenceEffects = (ctx: PlanContext, entry: SlidePlanEntry, found: Map<string, Found>): SeqEffect[] => {
    let effects = inputEffects(ctx, entry, found).filter((e) => (typeof e.el !== "string" || !entry.removed(e.el))
        && (typeof e.seq !== "string" || e.seq === "main" || !entry.removed(e.seq)))
    const seqOf = (seq: PlannedAnimSeq): AnimElement | "main" => seq.kind === "main" ? "main" : seq.el
    for (const anim of entry.anims)
        if (anim.action === "clear") {
            const nth = anim.nth
            effects = effects.filter((e) => !((anim.seq === null || seqOf(anim.seq) === e.seq) && (anim.target === null || anim.target === e.el)
                && (nth === undefined || (e.input !== undefined && nth.includes(e.input)))))
        }
        else {
            const seq = seqOf(anim.seq)
            const added = anim.steps.flatMap((st) => {
                const move = st.type !== "path" || st.part !== null ? undefined : st.motion !== undefined ? "drawn" as const : moveEnd(st)
                const dim = st.type === "emphasis" && st.effect === "transparency" && st.part === null ? (st.amount ?? 50) > 0 : undefined
                return effectsOf({ seq, el: st.target, type: st.type, effect: st.effect, start: st.start, label: st.label,
                    ...move !== undefined && { move }, ...dim !== undefined && { dim } }, st.part, null)
            })
            const after = effects.findLastIndex((e) => e.seq === seq)
            effects.splice(after < 0 ? effects.length : after + 1, 0, ...added)
        }
    return effects
}

/**  the effect types of a send as pptc writes it -- the packet's
     entrance, motion path and exit --, and the effects of the arrival
     ring that may follow it: the helper's appearance, jump, growth and
     fade  */
const SEND = [ "entrance", "path", "exit" ]
const RING = [ "entrance:appear", "path:lineRight", "emphasis:growShrink", "exit:fade" ]

/**
 *  The sends among the effects of one sequence, as anim.explain writes
 *  them: a packet's entrance, motion path and exit one after the other
 *  (the path and the exit with the entrance), each on the whole element;
 *  and the arrival ring that directly follows a send (an element's
 *  appearance, jump, growth and fade, with them, on the whole element).
 *
 *  @param effects - the effects of one sequence, in order
 *  @returns the effects of the sends and their rings, each with the
 *           packet it belongs to and whether it is its ring's
 */
export const sendsOf = (effects: SeqEffect[]): Map<SeqEffect, { packet: AnimElement, ring: boolean }> => {
    const sends = new Map<SeqEffect, { packet: AnimElement, ring: boolean }>()
    for (let i = 0; i + SEND.length <= effects.length; i++) {
        const send = effects.slice(i, i + SEND.length)
        const packet = (send[0] as SeqEffect).el
        if (!send.every((e, k) => e.el === packet && e.part === null && e.type === SEND[k] && (k === 0 || e.start === "with")))
            continue
        send.forEach((e) => sends.set(e, { packet, ring: false }))
        const ring = effects.slice(i + SEND.length, i + SEND.length + RING.length)
        const helper = ring[0]?.el
        if (ring.length === RING.length && helper !== packet && ring.every((e, k) => e.el === helper && e.part === null && e.start === "with"
            && `${e.type}:${e.effect}` === RING[k])) {
            ring.forEach((e) => sends.set(e, { packet, ring: true }))
            i += RING.length
        }
        i += SEND.length - 1
    }
    return sends
}
