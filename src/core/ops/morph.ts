/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/morph: the Morph transition -- the sugar op slide.morph (copy a
**  slide, apply the changes to the copy, give it the Morph transition) and
**  the pairing report of every slide the document gives a Morph: which
**  elements PowerPoint morphs from the previous slide, which fade out and
**  which fade in. The pairing follows what Microsoft documents ("Morph
**  transition: Tips and tricks", support.microsoft.com): two elements of
**  the same type named alike with a leading `!!` always morph, a `!!`
**  element never pairs with one without; charts cross-fade. Beyond that
**  the report labels PowerPoint's undocumented matching as a heuristic:
**  the same name and type (a duplicated slide keeps its names) -- a shape
**  only with the same text: one whose text changes fades out and in, as
**  the video check of PowerPoint's slide show showed --, else the same
**  type and the same text or picture. W_MORPH_UNMATCHED flags an element
**  that looks meant to morph but has no partner, W_MORPH_HIDDEN a Morph
**  slide the slide show skips (hidden -- the copy slide.morph makes of a
**  hidden slide stays hidden, as slide.copy keeps it). The arrival-ring
**  helpers of anim.explain (off the slide) take no part.
*/

import { PptcError } from "../../infra/errors.js"
import type { MorphChange, SlideMorphOp } from "../../schema/ops.js"
import type { ElementSpec } from "../../schema/payloads.js"
import { richTextToPlain, type LintWarning } from "../lint.js"
import { isFooterKind, type ShapeInfo } from "../model.js"
import { addressPath, allElements, editableShapes, topPlanned } from "./address.js"
import { sequenceEffects } from "./anim-seq.js"
import { dropExplainNotes } from "./explain.js"
import { dropRippleHelpers, rippleHelpers } from "./ripple.js"
import { resolveEntry } from "./fill-common.js"
import { elementKey, fileStep, keyPath, registerRef, slideAddrOf, type AnimElement, type OpHandler, type PlanContext,
    type SlidePlanEntry } from "./registry.js"
import { planTransition } from "./transition.js"

/**  the kinds of elements Morph pairs among themselves  */
type MorphKind = "shape" | "connector" | "picture" | "table" | "chart" | "group" | "other"

/**  one element of a slide as the document leaves it, as the pairing
     sees it  */
interface MorphElement {
    /**  its full shape name, null when it is generated later with a
         suffix of its own (it pairs by name with nothing)  */
    full: string | null
    /**  its name as ops address it (without a generated suffix)  */
    name: string
    kind: MorphKind
    /**  its text, or its picture; "" when none  */
    content: string
    /**  a placeholder (a title's text changes from slide to slide)  */
    placeholder?: true
}

/**  how an element pair matches: `!!` (forced by name), `name` (the same
     name and type), `content` (the same type and text or picture)  */
export type MorphMatch = "!!" | "name" | "content"

/**  the pairing of one slide with a Morph transition  */
export interface MorphReport {
    /**  the slide: its position in the output and its sldId (null for a
         slide the apply creates)  */
    index: number
    id: number | null
    /**  what morphs  */
    by: string
    /**  the element pairs, by the names ops address them; a chart pair
         cross-fades  */
    pairs: { from: string, to: string, match: MorphMatch, crossfade?: true }[]
    /**  elements of the previous slide without a partner: they fade out  */
    fadeOut: string[]
    /**  elements of the slide without a partner: they fade in  */
    fadeIn: string[]
}

/**  the generated suffix of a shape name (an unnamed element's whole
     name)  */
const SUFFIX = /(^|-)[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/

/**  the Morph kind of a shape as read  */
const kindOfShape = (shape: ShapeInfo): MorphKind => {
    switch (shape.type) {
        case "placeholder":
        case "textbox":
        case "shape": return "shape"
        case "picture": return "picture"
        case "table":
        case "chart":
        case "group":
        case "connector": return shape.type
        default: return "other"
    }
}

/**  the Morph kind of a planned element  */
const kindOfSpec = (spec: ElementSpec): MorphKind =>
    spec.type === "textbox" || spec.type === "shape" ? "shape" : spec.type === "image" ? "picture" : spec.type

/**  the content of a planned element: its text or picture  */
const contentOfSpec = (spec: ElementSpec): string =>
    (spec.type === "textbox" || spec.type === "shape") && spec.text !== undefined ? richTextToPlain(spec.text).join("\n")
        : spec.type === "image" ? spec.path : ""

/**
 *  The top-level elements of a slide as the document leaves it: its
 *  existing ones (the removed left out, renames, text and pictures an
 *  op set; a placeholder only when it shows something, the footer band
 *  never -- the slide show shows the same on both slides), then the
 *  elements planned on it.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @returns the elements in stacking order
 */
const morphElements = (ctx: PlanContext, entry: SlidePlanEntry): MorphElement[] => {
    const out: MorphElement[] = []
    const shapes = editableShapes(ctx, entry)
    const helpers = new Set(rippleHelpers(ctx, entry).map((h) => h.el))
    for (const found of allElements(entry, shapes).filter((f) => f.parent === null && !helpers.has(f.key))) {
        const key = found.key
        const fill = entry.fills.findLast((f) => f.phName === key)
        if (found.shape.placeholderKind !== null && isFooterKind(found.shape.placeholderKind))
            continue
        const edit = entry.edits.findLast((e) => e.name === key && (e.set.text !== undefined || e.set.image !== undefined))
        const text = edit?.set.text !== undefined ? richTextToPlain(edit.set.text).join("\n")
            : fill?.text !== undefined && !fill.append ? richTextToPlain(fill.text).join("\n") : found.shape.text ?? ""
        const image = edit?.set.image ?? fill?.image ?? found.shape.image ?? null
        const content = found.shape.type === "picture" || image !== null && fill?.image !== undefined ? `@${image ?? ""}` : text
        if (found.shape.type === "placeholder" && content === "")
            continue
        out.push({ full: found.name, name: found.name.replace(SUFFIX, "") || found.shape.type, kind: kindOfShape(found.shape), content,
            ...found.shape.type === "placeholder" && { placeholder: true as const } })
    }
    for (const element of topPlanned(entry, shapes).filter((e) => !helpers.has(e))) {
        const base = element.rename ?? element.name ?? element.spec.type
        const full = element.rename ?? (forced(element.name) ? element.name
            : element.uid === undefined ? null : `${element.name !== null ? `${element.name}-` : ""}${element.uid}`)
        const spec = element.spec
        out.push({ full, name: base, kind: kindOfSpec(spec), content: spec.type === "image" ? `@${contentOfSpec(spec)}` : contentOfSpec(spec) })
    }
    return out
}

/**  whether a name forces a pair  */
const forced = (name: string | null): boolean => name !== null && name.startsWith("!!")

/**
 *  Pair the elements of two consecutive slides as Morph does: `!!` names
 *  first, then the same name and type, then the same type and content.
 *
 *  @param before - the previous slide's elements
 *  @param after - the Morph slide's elements
 *  @returns the pairs and the elements left without a partner
 */
const pairElements = (before: MorphElement[], after: MorphElement[]): { pairs: [ MorphElement, MorphElement, MorphMatch ][],
    out: MorphElement[], in: MorphElement[] } => {
    const pairs: [ MorphElement, MorphElement, MorphMatch ][] = []
    const free = new Set(before)
    const take = (match: MorphMatch, pick: (a: MorphElement, b: MorphElement) => boolean): void => {
        for (const b of after) {
            if (pairs.some(([ , p ]) => p === b))
                continue
            const a = [ ...free ].find((x) => x.kind === b.kind && forced(x.full) === forced(b.full) && pick(x, b))
            if (a !== undefined) {
                free.delete(a)
                pairs.push([ a, b, match ])
            }
        }
    }
    take("!!", (a, b) => forced(b.full) && a.full === b.full)
    /*  a shape whose text changes does not pair by its name (seen in
        PowerPoint's own slide show: it fades out, the new one fades in --
        "!!" forces the pair, as Microsoft documents)  */
    take("name", (a, b) => !forced(b.full) && a.full !== null && a.full === b.full && (b.kind !== "shape" || a.content === b.content))
    take("content", (a, b) => !forced(b.full) && a.content !== "" && a.content === b.content)
    return { pairs, out: before.filter((a) => free.has(a)), in: after.filter((b) => !pairs.some(([ , p ]) => p === b)) }
}

/**
 *  The pairing of every slide the document gives a Morph transition with
 *  the slide shown before it (in the final order, hidden slides left
 *  out), and the W_MORPH_UNMATCHED
 *  findings: a `!!` element without a partner of its name and type, a
 *  `!!` name twice on a slide, an element without a partner while the
 *  other slide leaves one of its name (as ops address it) without one --
 *  separately added elements get names of their own, or their types
 *  differ.
 *
 *  @param ctx - the plan context after the whole document
 *  @returns the reports in slide order
 */
export const planMorphs = (ctx: PlanContext): MorphReport[] => {
    const reports: MorphReport[] = []
    ctx.plan.entries.forEach((entry, index) => {
        const transition = entry.transition
        if (transition === null || transition.kind !== "set" || transition.type !== "morph")
            return
        /*  the slide the show comes from: the last one before it not
            hidden  */
        const prev = ctx.plan.entries.slice(0, index).findLast((e) => !e.hidden)
        const before = prev === undefined ? [] : morphElements(ctx, prev)
        const after = morphElements(ctx, entry)
        const { pairs, out, in: fadeIn } = pairElements(before, after)
        reports.push({ index, id: entry.virtualId > 0 ? entry.virtualId : null, by: transition.dir,
            pairs: pairs.map(([ a, b, match ]) => ({ from: a.name, to: b.name, match, ...a.kind === "chart" && { crossfade: true as const } })),
            fadeOut: out.map((a) => a.name), fadeIn: fadeIn.map((b) => b.name) })
        const slide = slideAddrOf(ctx, entry)

        /*  a hidden slide never shows: its Morph never plays  */
        if (entry.hidden)
            ctx.plan.warnings.push({ code: "W_MORPH_HIDDEN", slide, message: `slide ${index} has the Morph transition but is hidden: `
                + "the slide show skips it, its Morph never plays (a slide.morph copy of a hidden slide stays hidden) -- show it "
                + "(slide.fill hidden: false) when the Morph is meant to play" })
        if (prev === undefined)
            return
        const warn = (element: string, message: string): void => {
            ctx.plan.warnings.push({ code: "W_MORPH_UNMATCHED", slide, element, message } satisfies LintWarning)
        }
        for (const [ side, list ] of [ [ "previous", before ], [ "Morph", after ] ] as const) {
            const names = list.filter((e) => forced(e.full)).map((e) => e.full as string)
            for (const name of new Set(names.filter((n, i) => names.indexOf(n) !== i)))
                warn(name, `the ${side} slide has two elements named '${name}': Morph pairs each '!!' name once -- give every pair a name `
                    + "of its own (el.set rename)")
        }
        for (const e of [ ...out, ...fadeIn ]) {
            const mine = out.includes(e)
            const other = mine ? fadeIn : out
            if (forced(e.full)) {
                warn(e.name, `'${e.name}' is named for Morph but the ${mine ? "Morph" : "previous"} slide has no ${e.kind} of that name: `
                    + `it fades ${mine ? "out" : "in"} instead -- name its partner '${e.name}' too (el.set rename)`)
                continue
            }
            if (mine)
                continue
            const twin = other.find((o) => o.name === e.name)
            /*  a placeholder's new text (the next title) is no slip  */
            if (twin !== undefined && !(twin.full === e.full && e.placeholder === true))
                warn(e.name, twin.kind !== e.kind
                    ? `'${e.name}' is a ${e.kind} on this slide but a ${twin.kind} on the previous one: Morph pairs only elements of one type `
                        + "-- it fades in, the other out"
                    : twin.full === e.full
                        ? `'${e.name}' changes its text: PowerPoint morphs a shape with another text only as a '!!' pair -- it fades in, the `
                            + `old one out${transition.dir === "object" ? "" : " (its matching words still move)"}; rename both to '!!${e.name}' (el.set `
                            + "rename) to morph it"
                        : `'${e.name}' has no Morph partner: the previous slide's '${twin.name}' carries another full name (elements added `
                            + `separately get names of their own) -- it fades in, the other out; rename both to '!!${e.name}' (el.set `
                            + "rename) to morph them")
        }
    })
    return reports
}

/**
 *  The triggers of a slide's interactive sequences as the document leaves
 *  them so far (the input's and the planned ones): each as the paths of
 *  full names an address of it may name -- as read, and as the document
 *  leaves the names.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @returns the paths
 */
const triggerPaths = (ctx: PlanContext, entry: SlidePlanEntry): string[][] => {
    const source = entry.source
    const input = source.kind === "self" ? ctx.deck.slides.find((s) => s.part === source.part)?.animations?.triggers ?? [] : []
    const found = allElements(entry, editableShapes(ctx, entry))
    const els: AnimElement[] = [ ...input.map((t) => elementKey(addressPath(t.click))),
        ...entry.anims.flatMap((a) => a.seq !== null && a.seq.kind === "trigger" ? [ a.seq.el ] : []) ]
    return els.flatMap((el) => typeof el !== "string" ? [ [ el.rename ?? el.name ?? el.spec.type ] ]
        : [ keyPath(el), ...found.filter((f) => f.key === el).map((f) => f.label.split(" / ")) ])
}

/**  the name of the temporary ref a slide.morph's changes address the
     copy by (refs of the document start with a letter)  */
const COPY_REF = "_morph"

/**  op handler: slide.morph -- copy a slide right after it (its
     animations dropped, with the notes paragraphs anim.explain wrote of
     them), apply the changes to the copy in order, give the copy the
     Morph transition  */
export const slideMorph: OpHandler<SlideMorphOp> = {
    name: "slide.morph",
    plan(ctx, op): void {
        const source = resolveEntry(ctx, op.from)
        const copy = source.copy(ctx.nextVirtualId--)
        ctx.plan.entries.splice(ctx.plan.entries.indexOf(source) + 1, 0, copy)
        registerRef(ctx, op.ref, copy)

        /*  the copy drops its timeline: the planned effects and the ones
            the source slide has -- and what an anim.explain wrote of them
            into the speaker notes (only when there is a timeline to drop:
            "[n] ..." notes of a slide without one are the author's own)  */
        const triggers = triggerPaths(ctx, copy)
        const found = new Map(allElements(copy, editableShapes(ctx, copy)).map((f) => [ f.key, f ]))
        const timed = sequenceEffects(ctx, copy, found).length > 0
        copy.steps = copy.steps.filter((s) => s.kind !== "anim")
        fileStep(copy, { kind: "anim", anim: { action: "clear", seq: null, target: null } })
        if (timed)
            dropExplainNotes(ctx, copy, triggers)
        /*  ... and the explainers' ring helpers  */
        dropRippleHelpers(ctx, copy, null)
        copy.transition = planTransition({ type: "morph", by: op.by ?? "object", duration: op.duration ?? 1,
            ...op.advance !== undefined && { advance: op.advance } })

        /*  the changes, each planned as its op on the copy  */
        ctx.plan.refs.set(COPY_REF, copy)
        try {
            (op.changes ?? []).forEach((change: MorphChange, i) => {
                const handler = CHANGE_HANDLERS.get(change.op)
                try {
                    handler?.plan(ctx, { ...change, slide: `$${COPY_REF}` } as never)
                }
                catch (err) {
                    if (err instanceof PptcError)
                        throw new PptcError(err.code, `change ${i} (${change.op}): ${err.message}`, err.details)
                    throw err
                }
            })
        }
        finally {
            ctx.plan.refs.delete(COPY_REF)
        }
    }
}

/**  the handlers of the changes slide.morph takes (el.add, el.set,
     el.rm), set by the planner (they live in modules importing this one)  */
const CHANGE_HANDLERS = new Map<string, OpHandler>()

/**
 *  Register the handlers slide.morph plans its changes with.
 *
 *  @param handlers - el.add, el.set and el.rm
 */
export const useChangeHandlers = (handlers: OpHandler[]): void => {
    for (const h of handlers)
        CHANGE_HANDLERS.set(h.name, h)
}
