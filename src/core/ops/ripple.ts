/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/ripple: the lifecycle of anim.explain's arrival-ring helpers
**  -- one per sequence (`PptcRipple`, a trigger's `PptcRipple <trigger>`),
**  a circle pptc adds off the slide whose effects ring where a sent packet
**  arrives. A helper is found by its name and its make (a shape without
**  text and fill, wholly off the slide -- a user's element of such a name
**  is none), reused (to the front again, recoloured on request), renamed
**  along with its trigger, and removed with the timeline that animated
**  it: a slide.morph copy, a replacing explainer without rings, an el.rm,
**  anim.clear or anim.set replace that leaves it without a ring.
*/

import { PptcError } from "../../infra/errors.js"
import type { AnimSequence } from "../../schema/payloads.js"
import { dropEdits, dropSteps, fileStep, type AnimElement, type PlanContext, type PlannedAnimSeq, type PlannedElement,
    type SlidePlanEntry } from "./registry.js"
import { addressText, allElements, editableShapes, plannedOf, siblings, topPlanned } from "./address.js"
import { dropAnimsOf, sendsOf, sequenceEffects, type AnimResolved, type SeqEffect } from "./anim-seq.js"

/**  the arrival ring: a circle of 0.3 in with a 3 pt line (accent2, no
     tint) that jumps to the arrival in 0.01 s, then grows to 400 % in
     0.6 s (put back to its size when done) and fades out in the second
     part of the grow -- from 40 % of it, in 0.36 s: a clear pulse ring  */
export const RIPPLE = { color: "accent2", size: 0.3, line: 3, jump: 0.01, grow: 400, duration: 0.6, fadeAfter: 0.24, fade: 0.36 }

/**  the name of the arrival-ring helper of the main sequence; a
     trigger's is `PptcRipple <trigger>`  */
export const RIPPLE_HELPER = "PptcRipple"

/**
 *  Whether a name is one of the arrival-ring helpers' names.
 *
 *  @param name - the element's name
 *  @returns true for `PptcRipple` and `PptcRipple <trigger>`
 */
export const isRippleName = (name: string): boolean => name === RIPPLE_HELPER || name.startsWith(`${RIPPLE_HELPER} `)

/**
 *  The name of a sequence's ring helper.
 *
 *  @param on - the sequence as an op names it
 *  @returns `PptcRipple` for the main sequence, `PptcRipple <trigger>` for
 *           the one a click on the trigger starts
 */
export const rippleName = (on: AnimSequence | undefined): string =>
    on === undefined || on === "main" ? RIPPLE_HELPER : `${RIPPLE_HELPER} ${addressText(on.click)}`

/**  whether a frame lies wholly off a slide (the size in inches; a
     frame without a size as a point)  */
const offSlide = (frame: { x: number, y: number, w?: number | undefined, h?: number | undefined } | null | undefined,
    size: { w: number, h: number }): boolean =>
    frame !== null && frame !== undefined && (frame.x >= size.w || frame.y >= size.h || frame.x + (frame.w ?? 0) <= 0
        || frame.y + (frame.h ?? 0) <= 0)

/**  the slide's top-level element of a ring helper's name as the
     document leaves it: the helper -- planned by an explainer under its
     exact name, or an existing one --, a shape as pptc adds it: no text,
     no fill, wholly off the slide (a user's element of such a name on
     the slide, or with text or a fill, is none); `foreign` for another
     element of that name, null for none  */
const helperOf = (ctx: PlanContext, entry: SlidePlanEntry, name: string): AnimResolved | "foreign" | null => {
    const shapes = editableShapes(ctx, entry)
    const size = ctx.deck.slideSize
    const planned = topPlanned(entry, shapes).find((e) => (e.rename ?? e.name) === name)
    if (planned !== undefined) {
        const spec = planned.spec
        return planned.rename === name && spec.type === "shape" && spec.text === undefined && spec.fill === undefined
            && offSlide(spec.frame, size) ? { el: planned, found: null, label: name } : "foreign"
    }
    const found = siblings(entry, shapes, null).find((f) => f.name === name && plannedOf(f) === null)
    if (found === undefined)
        return null
    const shape = found.shape
    return shape.type === "shape" && (shape.text ?? "") === "" && shape.fill === undefined && offSlide(shape.frame, size)
        ? { el: found.key, found, label: found.label } : "foreign"
}

/**
 *  The ring helpers of a slide as the document leaves it: its top-level
 *  elements under a helper's name that are helpers (not another element
 *  of that name).
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @returns the helpers (label: the helper's name)
 */
export const rippleHelpers = (ctx: PlanContext, entry: SlidePlanEntry): AnimResolved[] => {
    const shapes = editableShapes(ctx, entry)
    const names = [ ...topPlanned(entry, shapes).map((e) => e.rename ?? e.name ?? ""), ...siblings(entry, shapes, null).map((f) => f.name) ]
    return [ ...new Set(names.filter(isRippleName)) ].flatMap((name) => {
        const helper = helperOf(ctx, entry, name)
        return helper === null || helper === "foreign" ? [] : [ { ...helper, label: name } ]
    })
}

/**
 *  The arrival-ring helper of a sequence: the slide's (by its name, as
 *  pptc added it -- a shape without text), else one planned in the
 *  document, else a new one -- a circle off the slide, right of it (the
 *  static picture, print and PDF never show it). A ring colour given
 *  recolours it.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param name - the helper's name
 *  @param color - the ring's colour as given, undefined: its own (a new
 *                 one: accent2)
 *  @returns the helper
 *  @throws PptcError E_SCHEMA when another element carries the name
 */
export const rippleHelper = (ctx: PlanContext, entry: SlidePlanEntry, name: string, color: string | undefined): AnimResolved => {
    const found = helperOf(ctx, entry, name)
    if (found === "foreign")
        throw new PptcError("E_SCHEMA", `the slide has an element named '${name}' that is no arrival ring of pptc (pptc names its ring `
            + "helper so) -- rename that element (el.set rename), or send with 'arrive': 'pulse' or 'none'")
    /*  a helper reused comes to the front again: no shape added since
        covers its rings  */
    if (found !== null && typeof found.el !== "string") {
        if (color !== undefined && found.el.spec.type === "shape")
            found.el.spec.border = color
        fileStep(entry, { kind: "zOrder", target: found.el, zOrder: "front" })
        return { el: found.el, found: null, label: name }
    }
    if (found !== null && found.found !== null) {
        const f = found.found
        if (color !== undefined)
            fileStep(entry, { kind: "edit", edit: { name: f.key, ...f.shape.id > 0 && { id: f.shape.id }, set: { border: color } } })
        fileStep(entry, { kind: "zOrder", target: f.key, zOrder: "front" })
        return { el: f.key, found: f, label: f.label }
    }
    const size = ctx.deck.slideSize
    const element: PlannedElement = { name, rename: name, spec: { type: "shape", shape: "ellipse",
        frame: { x: Number((size.w + 0.5).toFixed(2)), y: 0.5, w: RIPPLE.size, h: RIPPLE.size }, border: color ?? RIPPLE.color,
        borderPt: RIPPLE.line } }
    fileStep(entry, { kind: "add", element, zOrder: "front" })
    return { el: element, found: null, label: name }
}

/**  remove one ring helper: a planned one with its steps, an existing one
     by a removal the guard expects -- the effects on it along  */
const dropHelper = (entry: SlidePlanEntry, helper: AnimResolved): void => {
    const el = helper.el
    if (typeof el !== "string") {
        dropAnimsOf(entry, (x) => x === el)
        dropSteps(entry, (s) => (s.kind === "add" && s.element === el) || (s.kind === "zOrder" && s.target === el))
        return
    }
    dropAnimsOf(entry, (x) => x === el)
    dropEdits(entry, el)
    fileStep(entry, { kind: "remove", name: el, helper: true })
}

/**
 *  Remove the ring helpers of a slide whose timeline goes (the copy
 *  slide.morph makes), or the one of a sequence an explainer replaces
 *  without rings: a planned one with its steps, an existing one by a
 *  removal the guard expects -- the effects on it along.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param names - the helpers' names (null: every helper of the slide)
 */
export const dropRippleHelpers = (ctx: PlanContext, entry: SlidePlanEntry, names: string[] | null): void => {
    for (const helper of rippleHelpers(ctx, entry).filter((h) => names === null || names.includes(h.label)))
        dropHelper(entry, helper)
}

/**  the effects of a slide's sequences as the document leaves them so far  */
const slideEffects = (ctx: PlanContext, entry: SlidePlanEntry): SeqEffect[] =>
    sequenceEffects(ctx, entry, new Map(allElements(entry, editableShapes(ctx, entry)).map((f) => [ f.key, f ])))

/**  give a ring helper another name: a planned one as planned, an
     existing one by an el.set rename  */
const renameHelper = (entry: SlidePlanEntry, helper: AnimResolved, name: string): void => {
    if (typeof helper.el !== "string") {
        helper.el.name = name
        helper.el.rename = name
        return
    }
    const f = helper.found
    entry.renamed.set(helper.el, name)
    fileStep(entry, { kind: "edit", edit: { name: helper.el, ...f !== null && f.shape.id > 0 && { id: f.shape.id }, set: { rename: name } } })
}

/**
 *  Keep one ring helper per sequence: a trigger's helper named after
 *  another address of the trigger (the trigger renamed since, or named
 *  another way) -- the helper its sequence's rings animate -- takes the
 *  name this explainer gives it.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param seq - the sequence
 *  @param name - the helper's name for this explainer
 */
export const adoptRippleHelper = (ctx: PlanContext, entry: SlidePlanEntry, seq: PlannedAnimSeq, name: string): void => {
    if (seq.kind === "main" || helperOf(ctx, entry, name) !== null)
        return
    const effects = slideEffects(ctx, entry)
    const helper = rippleHelpers(ctx, entry).find((h) => h.label !== RIPPLE_HELPER && h.label !== name
        && effects.some((e) => e.el === h.el && e.seq === seq.el))
    if (helper !== undefined)
        renameHelper(entry, helper, name)
}

/**
 *  Keep each sequence its own ring helper: the helper of the name this
 *  explainer gives that rings only in another trigger's sequence (that
 *  trigger renamed, another element now under its old name) takes the
 *  name of its own trigger as the document leaves it -- so this
 *  explainer neither reuses nor removes it. A helper whose rings lie in
 *  several sequences, or whose own name is taken, stays as it is.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param seq - the sequence
 *  @param name - the helper's name for this explainer
 */
export const claimRippleName = (ctx: PlanContext, entry: SlidePlanEntry, seq: PlannedAnimSeq, name: string): void => {
    const helper = rippleHelpers(ctx, entry).find((h) => h.label === name)
    if (helper === undefined)
        return
    const seqs = [ ...new Set(slideEffects(ctx, entry).filter((e) => e.el === helper.el).map((e) => e.seq)) ]
    const trigger = seqs[0]
    if (seqs.length !== 1 || trigger === undefined || trigger === "main" || (seq.kind === "trigger" && seq.el === trigger))
        return
    const label = typeof trigger !== "string" ? trigger.rename ?? trigger.name ?? trigger.spec.type
        : allElements(entry, editableShapes(ctx, entry)).find((f) => f.key === trigger)?.label
    const own = label === undefined ? null : `${RIPPLE_HELPER} ${label}`
    if (own !== null && own !== name && helperOf(ctx, entry, own) === null)
        renameHelper(entry, helper, own)
}

/**
 *  Remove the ring helpers no effect animates any more: an el.rm took
 *  the sends of a packet along -- their rings with them -- or a trigger
 *  with its sequence, an anim.clear or anim.set replace the rings, and
 *  a helper left without a ring goes, as a replacing explainer without
 *  rings removes it.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 */
export const dropIdleRippleHelpers = (ctx: PlanContext, entry: SlidePlanEntry): void => {
    const helpers = rippleHelpers(ctx, entry)
    if (helpers.length === 0)
        return
    const effects = slideEffects(ctx, entry)
    for (const helper of helpers.filter((h) => !effects.some((e) => e.el === h.el)))
        dropHelper(entry, helper)
}

/**
 *  Remove the arrival rings an earlier apply wrote of the packets an
 *  el.rm removes: in the slide's input a ring belongs to the send it
 *  directly follows (anim-seq `sendsOf`), so the helper's effects of
 *  those rings go by their positions among its effects of the sequence
 *  (the packets' own effects go with them; the rings planned in the
 *  document go with their packet by `PlannedAnimStep.of`). Call it
 *  before the removals are filed: the sends are read from the effects
 *  as the document leaves them so far.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param gone - whether an element is removed
 */
export const dropRingsOf = (ctx: PlanContext, entry: SlidePlanEntry, gone: (el: AnimElement) => boolean): void => {
    const helpers = rippleHelpers(ctx, entry).filter((h) => typeof h.el === "string")
    if (helpers.length === 0)
        return
    const effects = slideEffects(ctx, entry)
    const found = new Map(allElements(entry, editableShapes(ctx, entry)).map((f) => [ f.key, f ]))
    for (const seq of [ ...new Set(effects.map((e) => e.seq)) ]) {
        const sends = sendsOf(effects.filter((e) => e.seq === seq))
        for (const helper of helpers) {
            const nth = [ ...sends ].flatMap(([ e, send ]) => send.ring && e.el === helper.el && e.input !== undefined && gone(send.packet)
                ? [ e.input ] : [])
            const trigger = typeof seq === "string" && seq !== "main" ? found.get(seq) : undefined
            if (nth.length === 0 || (seq !== "main" && trigger === undefined))
                continue
            const id = helper.found !== null && helper.found.shape.id > 0 ? { id: helper.found.shape.id } : {}
            fileStep(entry, { kind: "anim", anim: { action: "clear", seq: trigger === undefined ? { kind: "main" } : { kind: "trigger",
                el: trigger.key, ...trigger.shape.id > 0 && { id: trigger.shape.id }, label: trigger.label }, target: helper.el, ...id, nth } })
        }
    }
}
