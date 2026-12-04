/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/anim: plan transformers for the animation ops -- anim.add (one
**  effect appended to a sequence), anim.set (a sequence's effects as one
**  list: appended, or in place of every effect it has) and anim.clear.
**  Every step's effect is checked against the catalogue (an unknown
**  effect or option names the valid ones), its target and a trigger are
**  resolved like el.set's addresses (an element planned in the document,
**  an existing one by name or group path, after renames), a paragraph or
**  chart part against the element's text and data as the document leaves
**  them. An exit effect on an element lying over text: W_ANIM_STATIC (the
**  static picture -- print, PDF, a viewer without animations -- shows the
**  element, not the text). An element whose text or chart data an op
**  sets loses its effects on the paragraphs, series and categories it no
**  longer has (`planTrims`, W_ANIM_DROPPED).
*/

import { PptcError } from "../../infra/errors.js"
import type { AnimAddOp, AnimClearOp, AnimSetOp } from "../../schema/ops.js"
import type { AnimSequence, AnimStep, AnimTarget, ElementAddress, ElementSpec, RichText } from "../../schema/payloads.js"
import { effectParams, findEffect, templateBody } from "../anim/effects.js"
import type { Frame } from "../model.js"
import { richTextToPlain, type LintWarning } from "../lint.js"
import { elementKey, fileStep, keyWithin, slideAddrOf, type AnimElement, type AnimPart, type OpHandler, type PlanContext,
    type PlannedAnim, type PlannedAnimSeq, type PlannedAnimStep, type PlannedElement, type PlannedTrim, type SlidePlanEntry,
    type SlideStep } from "./registry.js"
import { entryLayout, resolveEntry } from "./fill-common.js"
import { addressPath, allElements, editableShapes, resolveElement, type Found } from "./address.js"
import { coveredText, plannedFrame, specFrame } from "./elements.js"
import { dropIdleRippleHelpers } from "./explain.js"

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

/**  the input shape id of an existing element (absent on a new slide)  */
const idOf = (found: Found | null): { id?: number } => found !== null && found.shape.id > 0 ? { id: found.shape.id } : {}

/**  the sequence of an op  */
export const sequenceOf = (ctx: PlanContext, entry: SlidePlanEntry, on: AnimSequence | undefined): PlannedAnimSeq => {
    if (on === undefined || on === "main")
        return { kind: "main" }
    const trigger = resolveAnim(ctx, entry, on.click)
    return { kind: "trigger", el: trigger.el, ...idOf(trigger.found), label: trigger.label }
}

/**  the paragraphs of an element's text as the document leaves it so far
     (a planned element's text, the last el.set text or placeholder fill
     of an existing one, else its text as read); null when unknown  */
const paragraphsOf = (entry: SlidePlanEntry, target: AnimResolved): string[] | null => {
    if (typeof target.el !== "string") {
        const spec: ElementSpec = target.el.spec
        return (spec.type === "textbox" || spec.type === "shape") && spec.text !== undefined ? richTextToPlain(spec.text) : null
    }
    const key = target.el
    const edit = entry.edits.findLast((e) => e.name === key && e.set.text !== undefined)
    if (edit?.set.text !== undefined)
        return richTextToPlain(edit.set.text)
    const fill = entry.fills.findLast((f) => f.phName === key && f.text !== undefined && !f.append)
    if (fill?.text !== undefined)
        return richTextToPlain(fill.text)
    const text = target.found?.shape.text ?? null
    return text === null ? null : text.split("\n")
}

/**  the series and category counts of a chart as the document leaves it
     so far, null when the element is no chart  */
const chartOf = (entry: SlidePlanEntry, target: AnimResolved): { series: number, categories: number | null } | null => {
    if (typeof target.el !== "string") {
        const spec = target.el.spec
        if (spec.type !== "chart")
            return null
        const data = spec.data as { series?: unknown[], categories?: unknown[] }
        return { series: data.series?.length ?? 0, categories: data.categories?.length ?? null }
    }
    const chart = target.found?.shape.chart
    if (target.found?.shape.type !== "chart")
        return null
    const key = target.el
    const data = entry.edits.findLast((e) => e.name === key && e.set.data !== undefined)?.set.data as
        { series?: unknown[], categories?: unknown[] } | undefined
    return { series: data?.series?.length ?? chart?.series.length ?? 0,
        categories: data?.categories?.length ?? chart?.categories?.length ?? null }
}

/**  the part of a step's target, checked against the element  */
const partOf = (entry: SlidePlanEntry, target: AnimResolved, address: AnimTarget): AnimPart | null => {
    if (typeof address === "string" || Array.isArray(address))
        return null
    if ("paragraph" in address) {
        const paras = paragraphsOf(entry, target)
        const kind = typeof target.el === "string" ? target.found?.shape.type : target.el.spec.type
        if (kind !== undefined && ![ "placeholder", "textbox", "shape" ].includes(kind))
            throw new PptcError("E_SCHEMA", `'${target.label}' is a ${kind}: only text animates by paragraph`)
        const last = address.paragraph === "each" ? null : typeof address.paragraph === "number" ? address.paragraph : address.paragraph[1]
        if (paras !== null && last !== null && last >= paras.length)
            throw new PptcError("E_SCHEMA", `'${target.label}' has ${paras.length} paragraph(s) -- paragraph ${last} does not exist`)
        if (paras !== null && address.paragraph === "each" && paras.every((t) => t.trim() === ""))
            throw new PptcError("E_SCHEMA", `'${target.label}' has no text to animate by paragraph`)
        return { paragraph: address.paragraph }
    }
    const chart = chartOf(entry, target)
    if (chart === null)
        throw new PptcError("E_SCHEMA", `'${target.label}' is no chart: only a chart animates by series or category`)
    if ("series" in address) {
        if (address.series >= chart.series)
            throw new PptcError("E_SCHEMA", `chart '${target.label}' has ${chart.series} series -- series ${address.series} does not exist`)
        return { series: address.series }
    }
    if (chart.categories !== null && address.category >= chart.categories)
        throw new PptcError("E_SCHEMA", `chart '${target.label}' has ${chart.categories} categories -- category ${address.category} `
            + "does not exist")
    return { category: address.category }
}

/**  the element address of a step's target  */
const elementOf = (target: AnimTarget): ElementAddress =>
    typeof target === "string" || Array.isArray(target) ? target : target.el

/**
 *  Plan one effect: its effect checked against the catalogue (and what it
 *  takes: a colour, an amount, a path, a duration), its target resolved.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param step - the step as given
 *  @param at - its position in the op's list, for messages (null: anim.add
 *             and the callers that name the step themselves)
 *  @param resolved - the target resolved by the caller (the whole
 *                    element; the step's own target is not read), absent:
 *                    the step's target resolved here
 *  @returns the planned step
 *  @throws PptcError E_SCHEMA for an unknown effect, option or part, or a
 *          parameter the effect does not take; E_ADDR_NOTFOUND /
 *          E_ADDR_AMBIGUOUS for the target
 */
export const planStep = (ctx: PlanContext, entry: SlidePlanEntry, step: AnimStep, at: number | null,
    resolved?: AnimResolved): PlannedAnimStep => {
    const where = at === null ? "" : `step ${at}: `
    try {
        const ref = findEffect(step.type, step.effect, step.dir)
        if (typeof ref === "string")
            throw new PptcError("E_SCHEMA", ref)
        const params = effectParams(ref)
        if (step.color !== undefined && !params.color)
            throw new PptcError("E_SCHEMA", `${step.type} effect '${step.effect}' takes no 'color' (changeFillColor, changeLineColor and `
                + "changeFontColor do)")
        if (step.amount !== undefined && params.amount === null)
            throw new PptcError("E_SCHEMA", `${step.type} effect '${step.effect}' takes no 'amount' (growShrink, spin and transparency do)`)
        if (step.amount !== undefined && params.amount === "opacity" && step.amount > 100)
            throw new PptcError("E_SCHEMA", "the amount of transparency is a percentage (0-100)")
        if (step.amount === 0 && params.amount !== "opacity")
            throw new PptcError("E_SCHEMA", `${step.type} effect '${step.effect}' takes no 'amount' 0 -- only transparency does (0: `
                + "opaque again); leave 'amount' out for the effect's own")
        if (step.path !== undefined && !params.path)
            throw new PptcError("E_SCHEMA", "only a motion path (type 'path') takes a 'path'")
        if (step.ease !== undefined && !params.path)
            throw new PptcError("E_SCHEMA", `${step.type} effect '${step.effect}' takes no 'ease' -- only a motion path (type 'path') `
                + "does: leave it out")
        if (step.duration !== undefined && !params.duration)
            throw new PptcError("E_SCHEMA", `${step.type} effect '${step.effect}' has no duration of its own`)
        const target = resolved ?? resolveAnim(ctx, entry, elementOf(step.target))
        const part = resolved === undefined ? partOf(entry, target, step.target) : null
        return {
            target: target.el, ...idOf(target.found), label: target.label, part, type: step.type, effect: step.effect, dir: ref.dir,
            start: step.start ?? "click", delay: step.delay ?? 0, duration: step.duration ?? null, repeat: step.repeat ?? null,
            rewind: step.rewind ?? false, autoReverse: step.autoReverse ?? false, color: step.color ?? null,
            amount: step.amount ?? null, path: step.path ?? null, ...step.ease !== undefined && { ease: step.ease }
        }
    }
    catch (err) {
        if (err instanceof PptcError && where !== "")
            throw new PptcError(err.code, `${where}${err.message}`, err.details)
        throw err
    }
}

/**  the frame of an element an effect animates, null when unknown  */
export const frameOf = (ctx: PlanContext, entry: SlidePlanEntry, step: Pick<PlannedAnimStep, "target">): Frame | null => {
    if (typeof step.target !== "string")
        return specFrame(step.target.spec)
    const key = step.target
    const shape = allElements(entry, editableShapes(ctx, entry)).find((f) => f.key === key)?.shape
    const inherited = shape?.placeholderIdx === null || shape === undefined ? null
        : entryLayout(ctx, entry)?.placeholders.find((ph) => ph.idx === shape.placeholderIdx)?.frame ?? null
    return shape === undefined ? null : plannedFrame(entry, key, shape.frame ?? inherited)
}

/**
 *  W_ANIM_STATIC: an element an exit effect hides lies over text -- the
 *  static picture (print, PDF, a viewer without animations) shows the
 *  element, not the text under it. The end picture of a slide must be
 *  complete: only a helper element (a cue, a cover over nothing) leaves.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param step - the planned step
 *  @returns the warning, null when the element covers no text
 */
const lintStatic = (ctx: PlanContext, entry: SlidePlanEntry, step: PlannedAnimStep): LintWarning | null => {
    if (step.type !== "exit" || step.part !== null || (typeof step.target === "string" && step.target.includes("\u0001")))
        return null
    const frame = frameOf(ctx, entry, step)
    const covered = frame === null ? [] : coveredText(ctx, entry, step.target, frame)
    if (covered.length === 0)
        return null
    return { code: "W_ANIM_STATIC", slide: slideAddrOf(ctx, entry), element: step.label, covers: covered[0] as string,
        message: `'${step.label}' leaves by an exit effect but lies over the text of '${covered.join("', '")}': the static picture `
            + "(print, PDF, no animations) shows it, not the text -- keep the end picture complete (move it off the text, or let the "
            + "text enter instead)" }
}

/**  file the effects an op appends, with their lint  */
export const fileAdd = (ctx: PlanContext, entry: SlidePlanEntry, seq: PlannedAnimSeq, steps: PlannedAnimStep[]): void => {
    for (const step of steps) {
        const warning = lintStatic(ctx, entry, step)
        if (warning !== null)
            ctx.plan.warnings.push(warning)
    }
    fileStep(entry, { kind: "anim", anim: { action: "add", seq, steps } })
}

/**  op handler: anim.add -- one effect appended to a sequence  */
export const animAdd: OpHandler<AnimAddOp> = {
    name: "anim.add",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const step = Object.fromEntries(Object.entries(op).filter(([ k ]) => k !== "op" && k !== "slide" && k !== "on")) as AnimStep
        fileAdd(ctx, entry, sequenceOf(ctx, entry, op.on), [ planStep(ctx, entry, step, null) ])
    }
}

/**  op handler: anim.set -- a sequence's effects as one list, appended or
     in place of every effect it has (an explainer's ring helper left
     without a ring goes)  */
export const animSet: OpHandler<AnimSetOp> = {
    name: "anim.set",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const seq = sequenceOf(ctx, entry, op.on)
        const steps = op.steps.map((step, i) => planStep(ctx, entry, step, i))
        if (op.mode === "replace")
            fileStep(entry, { kind: "anim", anim: { action: "clear", seq, target: null } })
        if (steps.length > 0)
            fileAdd(ctx, entry, seq, steps)
        if (op.mode === "replace")
            dropIdleRippleHelpers(ctx, entry)
    }
}

/**  op handler: anim.clear -- the effects of a slide, of one sequence, of
     one element (an explainer's ring helper left without a ring goes)  */
export const animClear: OpHandler<AnimClearOp> = {
    name: "anim.clear",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const seq = op.on === undefined ? null : sequenceOf(ctx, entry, op.on)
        const target = op.target === undefined ? null : resolveAnim(ctx, entry, op.target)
        fileStep(entry, { kind: "anim", anim: { action: "clear", seq, target: target?.el ?? null, ...idOf(target?.found ?? null) } })
        dropIdleRippleHelpers(ctx, entry)
    }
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

/**  the paragraphs, series and categories of a trim  */
type Counts = Omit<PlannedTrim, "target" | "id">

/**  one effect of a sequence as the document leaves the slide's
     animations so far: its sequence (`main`, the trigger element), its
     element, the part of it (one paragraph -- `each`: the paragraphs a
     planned step builds as its text is written; null: the whole
     element), its type and start, its element's address as messages
     show it  */
export interface SeqEffect {
    seq: AnimElement | "main"
    el: AnimElement
    part: { paragraph: number | "each" } | { series: number } | { category: number } | null
    type: string
    start: "click" | "with" | "after"
    label: string
    /**  where a motion path leaves its element (absent: it is none, or it
         plays back -- `rewind`)  */
    move?: MoveEnd
    /**  a transparency emphasis: whether it dims its element (an amount
         above 0) or makes it opaque again (0)  */
    dim?: boolean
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
    return sequences.flatMap(({ seq, steps }) => steps.flatMap((step): SeqEffect[] => {
        const target = step.target
        const el = elementKey(addressPath(typeof target === "string" || Array.isArray(target) ? target : target.el))
        const part: AnimPart | null = typeof target === "string" || Array.isArray(target) ? null : "paragraph" in target
            ? { paragraph: target.paragraph } : "series" in target ? { series: target.series } : { category: target.category }
        const text = found.get(el)?.shape.text ?? null
        const move = step.type === "path" && part === null ? moveEnd({ effect: step.effect, dir: step.dir ?? "", path: step.path ?? null,
            rewind: step.rewind === true, autoReverse: step.autoReverse === true }) : undefined
        const dim = step.type === "emphasis" && step.effect === "transparency" && part === null ? (step.amount ?? 50) > 0 : undefined
        return effectsOf({ seq, el, type: step.type, start: step.start, label: found.get(el)?.label ?? el, ...move !== undefined && { move },
            ...dim !== undefined && { dim } }, part, text === null ? null : text.split("\n"))
    }))
}

/**  whether an effect animates a part the counts no longer have  */
const beyond = (effect: SeqEffect, counts: Counts): boolean => {
    const part = effect.part
    if (part === null)
        return false
    if ("series" in part)
        return counts.series !== undefined && part.series >= counts.series
    if ("category" in part)
        return counts.categories !== undefined && part.category >= counts.categories
    return counts.paragraphs !== undefined && part.paragraph !== "each" && part.paragraph >= counts.paragraphs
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
        if (anim.action === "clear")
            effects = effects.filter((e) => !((anim.seq === null || seqOf(anim.seq) === e.seq) && (anim.target === null || anim.target === e.el)))
        else {
            const seq = seqOf(anim.seq)
            const added = anim.steps.flatMap((st) => {
                const move = st.type !== "path" || st.part !== null ? undefined : st.motion !== undefined ? "drawn" as const : moveEnd(st)
                const dim = st.type === "emphasis" && st.effect === "transparency" && st.part === null ? (st.amount ?? 50) > 0 : undefined
                return effectsOf({ seq, el: st.target, type: st.type, start: st.start, label: st.label, ...move !== undefined && { move },
                    ...dim !== undefined && { dim } }, st.part, null)
            })
            const after = effects.findLastIndex((e) => e.seq === seq)
            effects.splice(after < 0 ? effects.length : after + 1, 0, ...added)
        }
    return effects
}

/**
 *  The effects that start on click once trimmed effects went: a click
 *  group whose click effect goes starts with its first remaining effect
 *  (as the engine's removal makes it), by the trimmed click effect.
 *
 *  @param effects - the effects as the document leaves them, in order
 *  @param gone - the trimmed effects
 *  @returns the effect starting on click now, by the trimmed click
 *           effect whose group it starts
 */
const promotedBy = (effects: SeqEffect[], gone: Set<SeqEffect>): Map<SeqEffect, SeqEffect> => {
    const promoted = new Map<SeqEffect, SeqEffect>()
    let click: SeqEffect | null = null
    let open = false
    for (const [ k, effect ] of effects.entries()) {
        if (effect.start === "click" || (k > 0 && effect.seq !== (effects[k - 1] as SeqEffect).seq)) {
            click = effect.start === "click" ? effect : null
            open = click !== null && gone.has(click)
            continue
        }
        if (open && click !== null && !gone.has(effect)) {
            promoted.set(click, effect)
            open = false
        }
    }
    return promoted
}

/**  the paragraphs of a text  */
const paragraphCount = (text: RichText): number => richTextToPlain(text).length

/**  the counts the steps leave the elements whose text or chart data an
     op sets: the last text counts (an appended one adds its
     paragraphs), the series and categories of the last data that give
     them; a removed element has none  */
const setCounts = (entry: SlidePlanEntry): Map<AnimElement, Counts> => {
    const counts = new Map<AnimElement, Counts>()
    for (const s of entry.steps) {
        if (s.kind === "fill" && s.fill.text !== undefined) {
            const was = counts.get(s.fill.phName)?.paragraphs
            if (!s.fill.append)
                counts.set(s.fill.phName, { paragraphs: paragraphCount(s.fill.text) })
            else if (was !== undefined)
                counts.set(s.fill.phName, { paragraphs: was + paragraphCount(s.fill.text) })
        }
        else if (s.kind === "edit" && s.edit.band === undefined) {
            const set = s.edit.set
            const data = set.data as { series?: unknown[], categories?: unknown[] } | undefined
            if (set.text !== undefined)
                counts.set(s.edit.name, { ...counts.get(s.edit.name), paragraphs: paragraphCount(set.text) })
            if (data?.series !== undefined)
                counts.set(s.edit.name, { ...counts.get(s.edit.name), series: data.series.length })
            if (data?.categories !== undefined)
                counts.set(s.edit.name, { ...counts.get(s.edit.name), categories: data.categories.length })
        }
        else if (s.kind === "remove")
            for (const key of [ ...counts.keys() ])
                if (typeof key === "string" && keyWithin(key, s.name))
                    counts.delete(key)
    }

    /*  an element planned in the document with an effect on a part: its
        text and data as written  */
    for (const element of entry.elements) {
        if (!entry.anims.some((a) => a.action === "add" && a.steps.some((st) => st.target === element && st.part !== null)))
            continue
        const spec = element.spec
        const data = spec.type === "chart" ? spec.data as { series?: unknown[], categories?: unknown[] } : undefined
        if ((spec.type === "textbox" || spec.type === "shape") && spec.text !== undefined)
            counts.set(element, { paragraphs: paragraphCount(spec.text) })
        else if (data !== undefined)
            counts.set(element, { ...data.series !== undefined && { series: data.series.length },
                ...data.categories !== undefined && { categories: data.categories.length } })
    }
    return counts
}

/**
 *  The trims of every slide after the whole document: an element whose
 *  text or chart data an op sets loses its effects on the paragraphs,
 *  series and categories it no longer has -- the engine removes them at
 *  the end of the slide pass, the content guard lets exactly them go.
 *  Those of the input and those planned on a part are reported unless
 *  an anim.clear (anim.set, anim.explain replace) removes them anyway
 *  (W_ANIM_DROPPED: the text changed deliberately; animate the element
 *  anew if it should still build).
 *
 *  @param ctx - the plan context with the whole document planned
 */
export const planTrims = (ctx: PlanContext): void => {
    for (const entry of ctx.plan.entries) {
        const counts = setCounts(entry)
        if (counts.size === 0)
            continue
        const found = new Map(allElements(entry, editableShapes(ctx, entry)).map((f) => [ f.key, f ]))

        const effects = sequenceEffects(ctx, entry, found)

        entry.trims = [ ...counts ].map(([ target, c ]): PlannedTrim => {
            const id = typeof target === "string" ? found.get(target)?.shape.id ?? 0 : 0
            return { target, ...id > 0 && { id }, ...c }
        })
        const trimmed = new Set(effects.filter((e) => entry.trims.some((trim) => e.el === trim.target && beyond(e, trim))))
        const promoted = promotedBy(effects, trimmed)
        for (const trim of entry.trims) {
            const gone = effects.filter((e) => e.el === trim.target && trimmed.has(e))
            if (gone.length === 0)
                continue
            const label = typeof trim.target === "string" ? found.get(trim.target)?.label ?? trim.target
                : trim.target.name ?? trim.target.spec.type
            const has = [ ...trim.paragraphs !== undefined ? [ `${trim.paragraphs} paragraph(s)` ] : [],
                ...trim.series !== undefined ? [ `${trim.series} series` ] : [],
                ...trim.categories !== undefined ? [ `${trim.categories} categories` ] : [] ]
            /*  a click whose effect goes is started by its next effect  */
            const clicks = [ ...new Set(gone.flatMap((e) => promoted.has(e) ? [ (promoted.get(e) as SeqEffect).label ] : [])) ]
            ctx.plan.warnings.push({ code: "W_ANIM_DROPPED", slide: slideAddrOf(ctx, entry), element: label,
                message: `'${label}' has ${has.join(" and ")} now: ${gone.length} animation effect(s) on the parts it no longer has go `
                    + "-- animate it anew (anim.set) if it should still build" + (clicks.length === 0 ? ""
                    : `; ${clicks.map((c) => `'${c}'`).join(", ")} played with a click that went and ${clicks.length === 1 ? "starts" : "start"} `
                        + "on click now (anim.set re-times the sequence if it should play with another click)") })
        }
    }
}
