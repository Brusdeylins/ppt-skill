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
**  element, not the text).
*/

import { PptcError } from "../../infra/errors.js"
import type { AnimAddOp, AnimClearOp, AnimSetOp } from "../../schema/ops.js"
import type { AnimSequence, AnimStep, AnimTarget, ElementAddress, ElementSpec } from "../../schema/payloads.js"
import { effectParams, findEffect } from "../anim/effects.js"
import type { Frame } from "../model.js"
import { richTextToPlain, type LintWarning } from "../lint.js"
import { fileStep, keyWithin, slideAddrOf, type AnimElement, type AnimPart, type OpHandler, type PlanContext, type PlannedAnim,
    type PlannedAnimSeq, type PlannedAnimStep, type PlannedElement, type SlidePlanEntry, type SlideStep } from "./registry.js"
import { entryLayout, resolveEntry } from "./fill-common.js"
import { allElements, editableShapes, resolveElement, type Found } from "./address.js"
import { coveredText, plannedFrame, specFrame } from "./elements.js"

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
 *  @returns the planned step
 *  @throws PptcError E_SCHEMA for an unknown effect, option or part, or a
 *          parameter the effect does not take; E_ADDR_NOTFOUND /
 *          E_ADDR_AMBIGUOUS for the target
 */
export const planStep = (ctx: PlanContext, entry: SlidePlanEntry, step: AnimStep, at: number | null): PlannedAnimStep => {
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
        if (step.path !== undefined && !params.path)
            throw new PptcError("E_SCHEMA", "only a motion path (type 'path') takes a 'path'")
        if (step.duration !== undefined && !params.duration)
            throw new PptcError("E_SCHEMA", `${step.type} effect '${step.effect}' has no duration of its own`)
        const target = resolveAnim(ctx, entry, elementOf(step.target))
        const part = partOf(entry, target, step.target)
        return {
            target: target.el, ...idOf(target.found), label: target.label, part, type: step.type, effect: step.effect, dir: ref.dir,
            start: step.start ?? "click", delay: step.delay ?? 0, duration: step.duration ?? null, repeat: step.repeat ?? null,
            rewind: step.rewind ?? false, autoReverse: step.autoReverse ?? false, color: step.color ?? null,
            amount: step.amount ?? null, path: step.path ?? null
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
     in place of every effect it has  */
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
    }
}

/**  op handler: anim.clear -- the effects of a slide, of one sequence, of
     one element  */
export const animClear: OpHandler<AnimClearOp> = {
    name: "anim.clear",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const seq = op.on === undefined ? null : sequenceOf(ctx, entry, op.on)
        const target = op.target === undefined ? null : resolveAnim(ctx, entry, op.target)
        fileStep(entry, { kind: "anim", anim: { action: "clear", seq, target: target?.el ?? null, ...idOf(target?.found ?? null) } })
    }
}

/**
 *  Drop the planned effects of an element an el.rm removes (and of the
 *  elements in it), and the sequences it triggers: the engine removes the
 *  existing ones with the element. A connector an explainer's move
 *  follows stays: the engine draws the path from it.
 *
 *  @param entry - the plan entry
 *  @param gone - whether an element is removed: an existing one by key,
 *                or a planned one
 *  @throws PptcError E_SCHEMA when the element is the connector of a move
 *          planned on the slide
 */
export const dropAnimsOf = (entry: SlidePlanEntry, gone: (el: AnimElement) => boolean): void => {
    for (const anim of entry.anims)
        for (const step of anim.action === "add" ? anim.steps : [])
            if (step.motion?.kind === "along" && gone(step.motion.connector) && !gone(step.target))
                throw new PptcError("E_SCHEMA", `connector '${step.motion.label}' guides the move of '${step.label}' an anim.explain `
                    + "planned -- remove the move first (anim.explain again, mode replace), or keep the connector")
    entry.steps = entry.steps.flatMap((s): SlideStep[] => {
        if (s.kind !== "anim")
            return [ s ]
        const anim: PlannedAnim = s.anim
        if (anim.seq !== null && anim.seq.kind === "trigger" && gone(anim.seq.el))
            return []
        if (anim.action === "clear")
            return anim.target !== null && gone(anim.target) ? [] : [ s ]
        const steps = anim.steps.filter((st) => !gone(st.target))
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
