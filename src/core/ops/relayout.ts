/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/relayout: the layout change of a kept slide (slide.fill
**  `layout`, PowerPoint's Home > Layout). The slide's placeholders are
**  matched to the new layout's by type and idx; a matched one keeps its
**  content and takes the new layout's frame unless it has one of its own,
**  an unmatched one with content stays (its frame written from the old
**  layout), an empty unmatched one goes; the new layout's placeholders the
**  slide lacks come empty (the footer band keeps its rules). The plan's
**  read model of the slide switches to the new layout, so the fills of
**  the same op and every later op address the new placeholders; the
**  connectors glued to a placeholder the new layout moves follow it.
*/

import { PptcError } from "../../infra/errors.js"
import { lintElementOverlap, lintPlaceholderText } from "../lint.js"
import { seedPlaceholderName, type Frame, type Layout, type Placeholder, type PlaceholderSlot, type ShapeInfo,
    type SlideSlot } from "../model.js"
import { blank, overlapObstacles } from "./elements.js"
import { entryLayout } from "./fill-common.js"
import { dropAnimsOf, removedBy } from "./anim-seq.js"
import { dropIdleRippleHelpers, dropRingsOf } from "./ripple.js"
import { planReroutes } from "./connectors.js"
import { dropEdits, dropSteps, fileStep, slideAddrOf, type PlanContext, type PlannedRelayout, type RelayoutAction,
    type RelayoutPlan, type SlidePlanEntry } from "./registry.js"

/**  the placeholder types of the footer band (and the header of notes)  */
const BANDS = [ "dt", "ftr", "sldNum", "hdr" ]

/**  the title types: a title takes only a title  */
const TITLES = [ "title", "ctrTitle" ]

/**  the text placeholder types: text moves freely between them  */
const TEXTS = [ "body", "subTitle", "obj" ]

/**  what a slide placeholder shows */
type Content = SlideSlot["content"]

/**  the type family: a title and a centered title are one  */
const family = (type: string): string => TITLES.includes(type) ? "title" : type

/**  the layout placeholder types a slide placeholder may take, by what it
     shows (an empty one by its own type): a picture, table or chart goes
     into its own kind or a content placeholder, text into any text one  */
const accepts = (slot: SlideSlot, content: Content): string[] => {
    if (TITLES.includes(slot.type))
        return TITLES
    switch (content) {
        case "picture": return [ "pic", "obj" ]
        case "table": return [ "tbl", "obj" ]
        case "chart": return [ "chart", "obj" ]
        case "graphic": return [ slot.type, "obj" ]
        case "text": return TEXTS
        default: return slot.type === "pic" ? [ "pic", "obj" ] : TEXTS.includes(slot.type) ? TEXTS : [ slot.type, "obj" ]
    }
}

/**  what a placeholder shows after the ops planned so far: its content,
     or a non-blank text or an image a fill or el.set of the document
     gives it  */
const shows = (entry: SlidePlanEntry, slot: SlideSlot): Content => {
    if (slot.content !== null)
        return slot.content
    if (entry.fills.some((f) => f.phName === slot.name && f.image !== undefined))
        return "picture"
    if (entry.fills.some((f) => f.phName === slot.name && !blank(f.text))
        || entry.edits.some((e) => e.name === slot.name && !blank(e.set.text)))
        return "text"
    return null
}

/**
 *  Match the placeholders of a slide to those of a layout, as PowerPoint
 *  does: same idx and type first, then same idx and a type that takes the
 *  content, then by type, then by what takes the content -- each round in
 *  idx order.
 *
 *  @param slots - the slide's placeholders with what they show
 *  @param targets - the layout's placeholders (footer band excluded)
 *  @returns the layout placeholder each matched slide placeholder takes
 */
const match = (slots: { slot: SlideSlot, content: Content }[], targets: PlaceholderSlot[]): Map<SlideSlot, PlaceholderSlot> => {
    const taken = new Map<SlideSlot, PlaceholderSlot>()
    const free = [ ...targets ].sort((a, b) => a.idx - b.idx)
    const order = [ ...slots ].sort((a, b) => a.slot.idx - b.slot.idx)
    const rounds: ((s: { slot: SlideSlot, content: Content }, t: PlaceholderSlot) => boolean)[] = [
        ({ slot }, t) => slot.idx === t.idx && family(slot.type) === family(t.type),
        ({ slot, content }, t) => slot.idx === t.idx && accepts(slot, content).includes(t.type),
        ({ slot }, t) => family(slot.type) === family(t.type),
        ({ slot, content }, t) => accepts(slot, content).includes(t.type)
    ]
    for (const round of rounds)
        for (const s of order) {
            if (taken.has(s.slot))
                continue
            const at = free.findIndex((t) => round(s, t))
            if (at >= 0) {
                taken.set(s.slot, free[at] as PlaceholderSlot)
                free.splice(at, 1)
            }
        }
    return taken
}

/**  whether two frames are the same (the read model rounds to 0.01 in)  */
const sameFrame = (a: Frame, b: Frame): boolean =>
    Math.abs(a.x - b.x) <= 0.011 && Math.abs(a.y - b.y) <= 0.011 && Math.abs(a.w - b.w) <= 0.011 && Math.abs(a.h - b.h) <= 0.011

/**  the shape of a placeholder: by name, the placeholder of its idx first  */
const shapeOf = (shapes: ShapeInfo[], slot: SlideSlot): ShapeInfo | undefined =>
    shapes.find((sh) => sh.name === slot.name && sh.placeholderIdx === slot.idx) ?? shapes.find((sh) => sh.name === slot.name)

/**  give pptc's own placeholder names (`PptcPh-<idx>`) of the placeholders
     a layout change moved to another idx the name of that idx -- one at a
     time while it is free, so no two shapes share a name -- and every
     name the plan already holds (fills, edits, stacking moves, removals,
     text.replace, animations) follows: the engine changes the layout
     first  */
const renameSeeded = (entry: SlidePlanEntry, actions: RelayoutAction[]): void => {
    const plan = entry.relayout as RelayoutPlan
    const names = new Set(plan.shapes.map((sh) => sh.name))
    const renames = new Map<string, string>()
    for (let changed = true; changed;) {
        changed = false
        for (const action of actions) {
            const name = action.rename ?? action.name
            const wanted = seedPlaceholderName(action.idx)
            if ((action.action === "retarget" || action.action === "orphan") && /^PptcPh-\d+$/.test(name)
                && name !== wanted && !names.has(wanted)) {
                names.delete(name)
                names.add(wanted)
                action.rename = wanted
                changed = true
            }
        }
    }
    for (const action of actions)
        if (action.rename !== undefined)
            renames.set(action.name, action.rename)
    if (renames.size === 0)
        return
    const to = (name: string): string => renames.get(name) ?? name
    /*  the glued ends of the connectors name the placeholders anew  */
    const reglue = (shape: ShapeInfo): void => {
        for (const end of [ shape.from, shape.to ])
            if (end !== undefined && typeof end.el === "string")
                end.el = to(end.el)
        shape.children?.forEach(reglue)
    }
    for (const shape of plan.shapes) {
        shape.name = to(shape.name)
        reglue(shape)
    }
    /*  and the glued ends of the connectors the document added  */
    for (const element of entry.elements)
        for (const end of [ element.glue?.from, element.glue?.to ])
            if (end !== undefined && typeof end.target === "string")
                end.target = to(end.target)
    for (const slot of plan.slots)
        slot.name = to(slot.name)
    entry.renamed = new Map([ ...entry.renamed ].map(([ key, name ]) => [ to(key), name ]))
    for (const step of entry.steps)
        switch (step.kind) {
            case "fill":
                step.fill.phName = to(step.fill.phName)
                break
            case "edit":
                step.edit.name = to(step.edit.name)
                break
            case "zOrder":
                if (typeof step.target === "string")
                    step.target = to(step.target)
                break
            case "remove":
                step.name = to(step.name)
                break
            case "replace":
                step.replace.skip = step.replace.skip.map(to)
                for (const cell of step.replace.skipCells)
                    cell.name = to(cell.name)
                break
            case "anim": {
                const anim = step.anim
                if (anim.seq !== null && anim.seq.kind === "trigger" && typeof anim.seq.el === "string")
                    anim.seq.el = to(anim.seq.el)
                if (anim.action === "clear" && typeof anim.target === "string")
                    anim.target = to(anim.target)
                if (anim.action === "add")
                    for (const st of anim.steps)
                        if (typeof st.target === "string")
                            st.target = to(st.target)
                break
            }
            default:
                break
        }
}

/**  the read model a first layout change starts from: the slide's
     placeholders and shapes as read  */
const startPlan = (ctx: PlanContext, part: string): RelayoutPlan => {
    const slide = ctx.deck.slides.find((s) => s.part === part)
    const shapes = structuredClone(slide?.shapes ?? [])
    const slots = structuredClone(slide?.slots ?? shapes.flatMap((sh) => sh.placeholderIdx === null ? [] : [ {
        name: sh.name, idx: sh.placeholderIdx, content: (sh.text ?? "").trim() === "" ? null : "text" as const,
        type: sh.placeholderKind === "title" ? "title" : sh.placeholderKind === "picture" ? "pic" : "obj" } ]))
    return { steps: [], slots, shapes }
}

/**
 *  Plan the layout change of a slide: match its placeholders to the new
 *  layout's, record what the engine does to each one, switch the plan's
 *  read model of the slide to the new layout and lint what moved (text
 *  that no longer fits, a kept placeholder covering the new ones).
 *
 *  @param ctx - planning context
 *  @param entry - the slide's plan entry
 *  @param layoutIndex - the deck layout the slide takes
 *  @throws PptcError E_SCHEMA for a slide added in the same document
 */
export const planRelayout = (ctx: PlanContext, entry: SlidePlanEntry, layoutIndex: number): void => {
    if (entry.source.kind !== "self")
        throw new PptcError("E_SCHEMA", "the slide is added in this document -- give the layout in its slide.add")
    if (layoutIndex === entry.layoutIndex)
        return
    const before: Layout | null = entryLayout(ctx, entry)
    const after = ctx.deckLayouts[layoutIndex] as Layout
    const targets = ctx.deck.layoutSlots?.[layoutIndex] ?? after.placeholders.map((p) => ({ idx: p.idx,
        type: p.kind === "title" ? "title" : p.kind === "subtitle" ? "subTitle" : p.kind === "picture" ? "pic" : "obj" }))
    entry.relayout ??= startPlan(ctx, entry.source.part)
    const plan = entry.relayout
    const gone = (slot: SlideSlot): boolean => entry.removeNames.includes(slot.name)

    /*  the footer band by type, every other placeholder by type and idx  */
    const live = plan.slots.filter((s) => !gone(s))
    const matched = match(live.filter((s) => !BANDS.includes(s.type)).map((slot) => ({ slot, content: shows(entry, slot) })),
        targets.filter((t) => !BANDS.includes(t.type)))
    for (const slot of live.filter((s) => BANDS.includes(s.type))) {
        const band = targets.find((t) => t.type === slot.type)
        if (band !== undefined)
            matched.set(slot, band)
    }

    /*  an unmatched placeholder with content keeps its idx unless the new
        layout or a placeholder that stays uses it  */
    const used = new Set([ ...targets.map((t) => t.idx), ...[ ...matched.values() ].map((t) => t.idx) ])
    let fresh = Math.max(0, ...used, ...plan.slots.map((s) => s.idx)) + 1
    const actions: RelayoutAction[] = []
    const kept: SlideSlot[] = []
    const addr = slideAddrOf(ctx, entry)
    const lints: (() => void)[] = []
    const moved: SlideSlot[] = []
    for (const slot of plan.slots) {
        const shape = shapeOf(plan.shapes, slot)
        const oldPh: Placeholder | undefined = before?.placeholders.find((p) => p.idx === slot.idx)
        const target = matched.get(slot)
        if (gone(slot)) {
            actions.push({ name: slot.name, action: "keep", type: slot.type, idx: slot.idx, frame: null })
            kept.push(slot)
            continue
        }
        if (target === undefined && shows(entry, slot) === null) {
            /*  it goes with what the document planned for it (as el.rm)  */
            actions.push({ name: slot.name, action: "remove", type: slot.type, idx: slot.idx, frame: null })
            if (shape !== undefined)
                plan.shapes.splice(plan.shapes.indexOf(shape), 1)
            dropEdits(entry, slot.name)
            dropSteps(entry, (s) => s.kind === "fill" && s.fill.phName === slot.name)
            dropAnimsOf(entry, removedBy([ slot.name ], []))
            dropRingsOf(ctx, entry, removedBy([ slot.name ], []))
            dropIdleRippleHelpers(ctx, entry)
            continue
        }
        let frame: RelayoutAction["frame"] = null
        let action: RelayoutAction
        const newPh = target === undefined ? undefined : after.placeholders.find((p) => p.idx === target.idx)
        if (target !== undefined) {
            /*  a frame of its own stays; one that is the old layout's
                (written by PowerPoint or a fill) follows the new layout --
                a table sizes itself, the footer band follows its rules  */
            const own = shape?.frame ?? null
            const follows = own === null || (oldPh?.frame != null && sameFrame(own, oldPh.frame) && shape?.rotation === undefined)
            if (follows && shape?.type !== "table" && !BANDS.includes(target.type))
                frame = shape?.type === "placeholder" ? (own === null ? null : "inherit") : newPh?.frame ?? null
            action = { name: slot.name, action: "retarget", type: target.type, idx: target.idx, frame }
        }
        else {
            /*  it stays where it was: the old layout's frame is written  */
            const idx = used.has(slot.idx) ? fresh++ : slot.idx
            used.add(idx)
            if ((shape?.frame ?? null) === null && oldPh?.frame != null)
                frame = oldPh.frame
            action = { name: slot.name, action: "orphan", type: slot.type, idx, frame }
        }
        actions.push(action)
        kept.push(slot)

        const was = shape?.frame ?? oldPh?.frame ?? null

        /*  the read model follows the engine  */
        const oldIdx = slot.idx
        slot.type = action.type
        slot.idx = action.idx
        if (shape !== undefined) {
            if (shape.placeholderIdx !== null)
                shape.placeholderIdx = action.idx
            if (newPh !== undefined && shape.placeholderKind !== null)
                shape.placeholderKind = newPh.kind
            if (frame === "inherit")
                shape.frame = null
            else if (frame !== null)
                shape.frame = { ...frame }
        }
        const frameNow = shape?.frame ?? (target !== undefined ? newPh?.frame : oldPh?.frame) ?? null
        /*  a placeholder the new layout moves: its glued connectors
            follow it  */
        if (was !== null && frameNow !== null && !sameFrame(was, frameNow))
            moved.push(slot)
        for (const fill of entry.fills.filter((f) => f.phName === slot.name && f.phIdx === oldIdx)) {
            fill.phIdx = action.idx
            if (frameNow !== null)
                fill.frame = { ...frameNow }
        }

        /*  text taking a new frame may no longer fit; a placeholder that
            stays may cover the new layout's  */
        if (action.action === "retarget" && newPh !== undefined && (shape?.frame ?? null) === null && shows(entry, slot) === "text") {
            const fill = entry.fills.findLast((f) => f.phName === slot.name && f.text !== undefined && !f.append)
            const text = fill?.text ?? shape?.text ?? null
            lints.push(() => {
                const warning = text === null ? null : lintPlaceholderText(text, newPh, addr,
                    { count: shape?.columns ?? 1, gap: shape?.columnGap ?? 0 })
                if (warning !== null)
                    ctx.plan.warnings.push(warning)
            })
        }
        /*  an orphan of an earlier layout change of the document that a
            placeholder of this layout takes keeps its frame: it may
            cover this layout's placeholders as well  */
        const wasOrphan = plan.steps.some((s) => s.actions.some((a) => a.action === "orphan" && (a.rename ?? a.name) === slot.name))
        const orphanFrame = action.action === "orphan" || (wasOrphan && frame === null) ? shape?.frame ?? null : null
        if (orphanFrame !== null && shape !== undefined)
            lints.push(() => {
                const overlap = lintElementOverlap(shape.name, orphanFrame, overlapObstacles(ctx, entry, shape.name), addr)
                if (overlap !== null)
                    ctx.plan.warnings.push(overlap)
            })
    }
    plan.slots = kept
    renameSeeded(entry, actions)

    /*  the new layout's placeholders the slide lacks come empty, as
        PowerPoint shows them with their prompt (the footer band follows
        its own rules)  */
    const create: { idx: number, name: string }[] = []
    const taken = new Set(matched.values())
    for (const target of targets.filter((t) => !BANDS.includes(t.type) && !taken.has(t))) {
        const newPh = after.placeholders.find((p) => p.idx === target.idx)
        let name = seedPlaceholderName(target.idx)
        for (let n = 2; plan.shapes.some((sh) => sh.name === name); n++)
            name = `${seedPlaceholderName(target.idx)}.${n}`
        create.push({ idx: target.idx, name })
        plan.slots.push({ name, type: target.type, idx: target.idx, content: null })
        plan.shapes.push({ name, id: 0, type: "placeholder", placeholderIdx: target.idx,
            placeholderKind: newPh?.kind ?? "other", frame: null, text: null })
    }
    const step: PlannedRelayout = { layoutIndex, actions, create }
    plan.steps.push(step)
    fileStep(entry, { kind: "relayout", relayout: step })
    entry.layoutIndex = layoutIndex
    for (const slot of moved)
        planReroutes(ctx, entry, slot.name, addr)
    for (const lint of lints)
        lint()
}
