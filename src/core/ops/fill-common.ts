/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/fill-common: shared planning logic for everything that fills
**  slides -- placeholder key resolution, fill planning and lint, selector
**  resolution against the evolving plan. Used by slide.add, slide.fill and
**  img.prompts.
*/

import { PptcError } from "../../infra/errors.js"
import { resolveSlide } from "../selector.js"
import { lintFontSize, lintPlaceholderText, richTextSizes, richTextToPlain } from "../lint.js"
import { isFooterKind, seedPlaceholderName, type BandType, type Layout, type Placeholder, type PlaceholderKind,
    type ShapeInfo } from "../model.js"
import type { PlaceholderFill } from "../../schema/ops.js"
import { focusPoint, type Background, type DateField, type RichText, type Transition } from "../../schema/payloads.js"
import { planTransition } from "./transition.js"
import { dropEdits, fileBand, fileStep, selectableEntries, slideAddrOf, stepTarget, supersedeText, type PlanContext,
    type DateSetting, type PlannedBackground, type SlidePlanEntry, type SlideStep } from "./registry.js"
import { startSection } from "./sections.js"

/**
 *  Resolve a slide selector against the current plan entries.
 *
 *  @param ctx - planning context
 *  @param selector - raw selector string (id:, title:, index:, $ref, digits)
 *  @returns the matching plan entry
 *  @throws PptcError E_ADDR_* when unmatched or ambiguous
 */
export const resolveEntry = (ctx: PlanContext, selector: string): SlidePlanEntry => {
    const view = selectableEntries(ctx)
    const refs = new Map([...ctx.plan.refs].map(([name, entry]) => [name, entry.virtualId]))
    const hit = resolveSlide(selector, view, refs)
    return (view.find((v) => v.id === hit.id) as { entry: SlidePlanEntry }).entry
}

/**
 *  The layout governing a plan entry (template layout for seed slides, deck
 *  layout for kept slides).
 *
 *  @param ctx - planning context
 *  @param entry - the plan entry
 *  @returns the layout, or null when unresolvable
 */
export const entryLayout = (ctx: PlanContext, entry: SlidePlanEntry): Layout | null => {
    /*  seed slides take the template's layouts when a template was given,
        else the deck's OWN layouts (seed-from-deck); kept slides always use
        the deck's layouts  */
    const layouts = entry.source.kind === "seed"
        ? (ctx.template?.layouts ?? ctx.deckLayouts)
        : ctx.deckLayouts
    return layouts[entry.layoutIndex] ?? null
}

/**
 *  Resolve a placeholder key ("0", "title", "subtitle", "body", "image:N",
 *  "text:N") to a concrete placeholder of a layout.
 *
 *  @param layout - the governing layout
 *  @param key - placeholder key from the ops document
 *  @returns the resolved placeholder
 *  @throws PptcError E_ADDR_NOTFOUND / E_ADDR_AMBIGUOUS
 */
export const resolvePlaceholderKey = (layout: Layout, key: string): Placeholder => {
    const all = layout.placeholders
    const byIdx = (idx: number): Placeholder => {
        const ph = all.find((p) => p.idx === idx)
        if (ph === undefined)
            throw new PptcError("E_ADDR_NOTFOUND",
                `layout '${layout.name}' has no placeholder idx ${idx}`,
                { available: all.map((p) => ({ idx: p.idx, kind: p.kind, name: p.name })) })
        return ph
    }
    if (/^\d+$/.test(key))
        return byIdx(Number(key))
    const m = /^(body|image|text):(\d+)$/.exec(key)
    if (m !== null)
        return byIdx(Number(m[2]))
    if (key === "title") {
        const ph = all.find((p) => p.kind === "title")
        if (ph === undefined)
            throw new PptcError("E_ADDR_NOTFOUND", `layout '${layout.name}' has no title placeholder`)
        return ph
    }
    if (key === "subtitle") {
        const ph = all.find((p) => p.kind === "subtitle")
            ?? all.find((p) => p.kind === "body" && p.frame !== null && p.frame.h < 0.8)
        if (ph === undefined)
            throw new PptcError("E_ADDR_NOTFOUND", `layout '${layout.name}' has no subtitle placeholder`)
        return ph
    }
    /*  "body" / "image": unique-kind shorthand  */
    const kind = key === "image" ? "picture" : "body"
    const matches = all.filter((p) => p.kind === kind)
    if (matches.length === 0)
        throw new PptcError("E_ADDR_NOTFOUND", `layout '${layout.name}' has no ${key} placeholder`)
    if (matches.length > 1)
        throw new PptcError("E_ADDR_AMBIGUOUS",
            `layout '${layout.name}' has ${matches.length} ${key} placeholders, use '${key}:N'`,
            { candidates: matches.map((p) => p.idx) })
    return matches[0] as Placeholder
}

/**
 *  The text columns of a slide's placeholder as the document leaves them
 *  so far: the slide's own (as read), an el.set of the document.
 *
 *  @param ctx - planning context
 *  @param entry - the plan entry
 *  @param idx - the placeholder idx
 *  @returns the column count and the gap in inches
 */
export const columnsOf = (ctx: PlanContext, entry: SlidePlanEntry, idx: number): { count: number, gap: number } => {
    const own = existingShapes(ctx, entry).find((sh) => sh.placeholderIdx === idx)
    const name = own?.name ?? seedPlaceholderName(idx)
    let count = own?.columns ?? 1
    let gap = own?.columnGap ?? 0
    for (const edit of entry.edits.filter((e) => e.name === name)) {
        count = edit.set.columns ?? count
        gap = edit.set.columnGap ?? gap
    }
    return { count, gap }
}

/**  the fill-capable fields shared by slide.add and slide.fill payloads  */
export interface FillProps {
    placeholders?: Record<string, PlaceholderFill> | undefined
    notes?: RichText | undefined
    footer?: string | undefined
    background?: Background | undefined
    hidden?: boolean | undefined
    slideNumber?: boolean | undefined
    date?: DateField | undefined
    section?: string | undefined
    transition?: Transition | undefined
}

/**
 *  The engine-addressable shape name of a placeholder on a planned slide.
 *  Seed slides carry pptc's normalized names; for kept slides the actual
 *  shape name is taken from the deck's read model.
 *
 *  @param ctx - planning context
 *  @param entry - the plan entry the placeholder lives on
 *  @param ph - the resolved layout placeholder
 *  @returns the shape name to address in the engine
 *  @throws PptcError E_ADDR_NOTFOUND when a kept slide does not instantiate
 *          the placeholder
 */
const placeholderShapeName = (ctx: PlanContext, entry: SlidePlanEntry, ph: Placeholder): string => {
    if (entry.source.kind === "seed")
        return seedPlaceholderName(ph.idx)
    const shapes = existingShapes(ctx, entry)
    const shape = shapes.find((sh) => sh.placeholderIdx === ph.idx)
    if (shape !== undefined)
        return shape.name

    /*  after a layout change of the document, a placeholder of the new
        layout the slide still lacks (an op removed the one it got) comes
        when a fill fills it  */
    const relayout = entry.relayout
    const step = relayout?.steps[relayout.steps.length - 1]
    if (relayout !== null && step !== undefined && !relayout.slots.some((s) => s.idx === ph.idx && !entry.removeNames.includes(s.name))) {
        let name = seedPlaceholderName(ph.idx)
        for (let n = 2; shapes.some((sh) => sh.name === name); n++)
            name = `${seedPlaceholderName(ph.idx)}.${n}`
        step.create.push({ idx: ph.idx, name })
        const type = ctx.deck.layoutSlots?.[entry.layoutIndex]?.find((s) => s.idx === ph.idx)?.type ?? "obj"
        relayout.slots.push({ name, type, idx: ph.idx, content: null })
        relayout.shapes.push({ name, id: 0, type: "placeholder", placeholderIdx: ph.idx, placeholderKind: ph.kind,
            frame: null, text: null })
        return name
    }
    throw new PptcError("E_ADDR_NOTFOUND",
        `slide has no placeholder idx ${ph.idx} -- it may have been deleted in PowerPoint`,
        { available: shapes.filter((sh) => sh.placeholderIdx !== null)
            .map((sh) => ({ idx: sh.placeholderIdx, name: sh.name })) })
}

/**  existing shapes of a kept slide as the plan sees them (after a layout
     change of the document), empty for new (seed) slides  */
export const existingShapes = (ctx: PlanContext, entry: SlidePlanEntry): ShapeInfo[] => {
    if (entry.source.kind !== "self")
        return []
    if (entry.relayout !== null)
        return entry.relayout.shapes
    const part = entry.source.part
    return ctx.deck.slides.find((s) => s.part === part)?.shapes ?? []
}

/**  what the slide shape of a placeholder holds when it can take no text
     -- a picture, table, chart or other graphic in its slot (a layout
     change may have moved one there, a fill of the document may give it
     an image) --, null when it takes text  */
const heldGraphic = (ctx: PlanContext, entry: SlidePlanEntry, idx: number): { name: string, what: string } | null => {
    if (entry.source.kind !== "self")
        return null
    const part = entry.source.part
    const shapes = existingShapes(ctx, entry)
    const slots = entry.relayout?.slots ?? ctx.deck.slides.find((s) => s.part === part)?.slots
        ?? shapes.flatMap((sh) => sh.placeholderIdx === null ? [] : [ { name: sh.name, idx: sh.placeholderIdx } ])
    for (const slot of slots.filter((s) => s.idx === idx && !entry.removeNames.includes(s.name))) {
        const type = shapes.find((sh) => sh.name === slot.name)?.type
        if (type === "picture" || type === "table" || type === "chart")
            return { name: slot.name, what: `a ${type}` }
        if (type === "other")
            return { name: slot.name, what: "a graphic" }
        if (entry.fills.some((f) => f.phName === slot.name && f.image !== undefined))
            return { name: slot.name, what: "a picture" }
    }
    return null
}

/*
**  The band model: the footer-band placeholders (footer, slide number,
**  date) a slide.fill sets anew. A `band` step replaces the slide's own
**  placeholder of its type by the layout's copy (named as the layout names
**  it); on a layout without one the slide keeps its own (a footer text goes
**  into it), `false` removes it. Ops address the placeholder by the slide's
**  own name before and after: a step after a `band` step of its type is
**  tagged with the type and addresses what that step left.
*/

/**  the band type of a placeholder kind, null for other kinds  */
export const bandOfKind = (kind: PlaceholderKind | null): BandType | null =>
    kind === "footer" ? "ftr" : kind === "slideNumber" ? "sldNum" : kind === "date" ? "dt" : null

/**  the slide's own footer-band placeholders of a type (a kept slide)  */
const ownBand = (ctx: PlanContext, entry: SlidePlanEntry, band: BandType): ShapeInfo[] =>
    existingShapes(ctx, entry).filter((sh) => bandOfKind(sh.placeholderKind) === band)

/**
 *  Whether the slide's layout has a footer-band placeholder of a type
 *  (a `band` step clones it); assumed when the read model does not tell.
 *
 *  @param ctx - planning context
 *  @param entry - the plan entry
 *  @param band - the band type
 *  @returns whether the layout has one
 */
export const layoutBand = (ctx: PlanContext, entry: SlidePlanEntry, band: BandType): boolean => {
    const slots = ctx.deck.layoutSlots?.[entry.layoutIndex]
    return slots === undefined || slots.some((s) => s.type === band)
}

/**
 *  The band tag of a step addressing an existing shape: its band type
 *  when it is a footer-band placeholder and a `band` step of that type
 *  that keeps one comes before (the step then addresses what that one
 *  left), else none.
 *
 *  @param entry - the plan entry
 *  @param shape - the addressed shape
 *  @returns the band type, undefined for a step addressing by name
 */
export const bandTag = (entry: SlidePlanEntry, shape: ShapeInfo): BandType | undefined => {
    const band = bandOfKind(shape.placeholderKind)
    const content = band === null ? null : entry.bandContent(band)
    return band === null || content === null || content === false ? undefined : band
}

/**
 *  Plan a footer-band field (slide.fill/slide.add `footer`, `slideNumber`,
 *  `date`): the steps addressing the slide's own placeholder of that type
 *  (el.set edits, stacking moves) address what the `band` step leaves --
 *  their text gives way to the layout's copy or a footer text, `false`
 *  drops them.
 *
 *  @param ctx - planning context
 *  @param entry - the plan entry
 *  @param band - the band type
 *  @param content - the footer text, true to show the layout's copy,
 *                   false to remove the placeholder
 */
const planBand = (ctx: PlanContext, entry: SlidePlanEntry, band: BandType, content: string | boolean, date?: DateSetting): void => {
    const names = ownBand(ctx, entry, band).map((sh) => sh.name)
    const ours = (s: SlideStep): boolean => {
        const target = stepTarget(s)
        return (target !== null && names.includes(target))
            || (s.kind === "edit" ? s.edit.band === band : (s.kind === "zOrder" || s.kind === "remove") && s.band === band)
    }
    const addressing = (s: SlideStep): boolean => (s.kind === "edit" || s.kind === "zOrder") && ours(s)
    if (content === false)
        names.forEach((name) => { dropEdits(entry, name) })
    else {
        /*  `true` on a layout without one keeps the slide's own as it is  */
        if (typeof content === "string" || layoutBand(ctx, entry, band))
            names.forEach((name) => supersedeText(entry, name))
        for (const s of entry.steps.filter(addressing))
            if (s.kind === "edit")
                s.edit.band = band
            else if (s.kind === "zOrder")
                s.band = band
    }
    fileBand(entry, { kind: "band", band, content, ...date !== undefined && { date } }, addressing, (s) => s.kind === "remove" && ours(s))
}

/**
 *  A background as the engine writes it: a picture's fit (default
 *  `crop`) and focus, a gradient's stops at their positions (evenly
 *  spaced where none is given, between the given ones), type and angle
 *  (default linear at 90 degrees, top to bottom).
 *
 *  @param bg - the background of the op
 *  @returns the planned background
 */
const plannedBackground = (bg: Background): PlannedBackground => {
    if (bg === "layout")
        return { kind: "layout" }
    if ("color" in bg)
        return { kind: "color", color: bg.color }
    if ("image" in bg)
        return { kind: "image", image: bg.image, fit: bg.fit ?? "crop", focus: bg.focus === undefined ? null : focusPoint(bg.focus) }
    const stops = bg.gradient.stops
    const pos = stops.map((s) => s.pos ?? null)
    pos[0] ??= 0
    pos[pos.length - 1] ??= 100
    /*  the stops without a position spread between their neighbours  */
    for (let i = 1; i < pos.length - 1; i++)
        if (pos[i] === null) {
            const next = pos.findIndex((p, k) => k > i && p !== null)
            const a = pos[i - 1] as number
            const b = pos[next] as number
            pos[i] = Math.round((a + (b - a) / (next - i + 1)) * 100) / 100
        }
    return { kind: "gradient", stops: stops.map((s, i) => ({ color: s.color, pos: pos[i] as number })), type: bg.gradient.type ?? "linear",
        angle: bg.gradient.angle ?? 90 }
}

/**
 *  Plan the fill portion of an op onto an entry: resolve placeholder keys,
 *  lint text capacity, track the slide title.
 *
 *  @param ctx - planning context
 *  @param entry - target plan entry
 *  @param fill - placeholders/notes/footer/background payload
 *  @param added - whether the op adds the slide (slide.add)
 *  @throws PptcError E_ADDR_* on unresolvable placeholders,
 *          E_SCHEMA when text/image is applied to an incompatible kind or
 *          the section name belongs to another section
 */
export const planFill = (ctx: PlanContext, entry: SlidePlanEntry, fill: FillProps, added = false): void => {
    const layout = entryLayout(ctx, entry)
    for (const [key, content] of Object.entries(fill.placeholders ?? {}) as [string, PlaceholderFill][]) {
        if (layout === null)
            throw new PptcError("E_ADDR_NOTFOUND",
                "cannot resolve placeholders: the slide's layout is unknown")
        const ph = resolvePlaceholderKey(layout, key)
        if (content.image !== undefined && ph.kind !== "picture")
            throw new PptcError("E_SCHEMA",
                `placeholder ${ph.idx} ('${ph.name}') is a ${ph.kind} placeholder, not a picture`)
        if (content.text !== undefined && ph.kind === "picture")
            throw new PptcError("E_SCHEMA",
                `placeholder ${ph.idx} ('${ph.name}') is a picture placeholder, cannot take text`)
        const held = content.text === undefined ? null : heldGraphic(ctx, entry, ph.idx)
        if (held !== null)
            throw new PptcError("E_SCHEMA", `placeholder ${ph.idx} ('${ph.name}') holds ${held.what} `
                + `('${held.name}') -- it takes no text; put the text into a text placeholder or a textbox `
                + "(state shows what each placeholder holds)")
        if (content.text !== undefined) {
            const slideAddr = slideAddrOf(ctx, entry)
            const warning = lintPlaceholderText(content.text, ph, slideAddr, columnsOf(ctx, entry, ph.idx))
            if (warning !== null)
                ctx.plan.warnings.push(warning)
            /*  warn on runs that override the template size below the readability
                floor; footer/slide-number/date placeholders use footer scale by
                design and are exempt (they reach this path only defensively)  */
            if (!isFooterKind(ph.kind)) {
                const tooSmall = lintFontSize({ placeholder: ph.idx }, richTextSizes(content.text), ctx.minFontPt, slideAddr)
                if (tooSmall !== null)
                    ctx.plan.warnings.push(tooSmall)
            }
            if (ph.kind === "title")
                entry.title = richTextToPlain(content.text).join(" ")
        }
        const phName = placeholderShapeName(ctx, entry, ph)
        /*  the fill rewrites the placeholder's text: the text of an
            earlier el.set on it gives way, its other fields format what
            the fill leaves  */
        if (content.text !== undefined && entry.edits.some((e) => e.name === phName && e.set.text !== undefined)) {
            if (content.append === true)
                throw new PptcError("E_SCHEMA", `placeholder ${ph.idx} ('${ph.name}') gets its text from an `
                    + "earlier el.set of the document -- give the whole text there instead of appending")
            supersedeText(entry, phName)
        }
        fileStep(entry, { kind: "fill", fill: {
            phIdx: ph.idx,
            phName,
            append: content.append ?? false,
            ...(content.text !== undefined && { text: content.text }),
            ...(content.image !== undefined && { image: content.image, fit: content.fit ?? "crop" }),
            ...(content.focus !== undefined && { focus: focusPoint(content.focus) }),
            ...(ph.frame !== null && { frame: ph.frame })
        } })
    }
    if (fill.notes !== undefined) {
        /*  the notes set here replace what an earlier text.replace found
            in the slide's existing notes  */
        for (const { replace } of entry.stepsOf("replace"))
            replace.notes = false
        fileStep(entry, { kind: "notes", text: fill.notes })
    }
    if (fill.footer !== undefined)
        planBand(ctx, entry, "ftr", fill.footer)
    if (fill.background !== undefined)
        fileStep(entry, { kind: "background", background: plannedBackground(fill.background) })
    if (fill.hidden !== undefined)
        entry.hidden = fill.hidden
    if (fill.slideNumber !== undefined)
        planBand(ctx, entry, "sldNum", fill.slideNumber)
    if (fill.date !== undefined)
        planBand(ctx, entry, "dt", fill.date !== false, typeof fill.date === "object" ? fill.date : undefined)
    if (fill.section !== undefined)
        startSection(ctx, entry, fill.section, added)
    if (fill.transition !== undefined)
        entry.transition = planTransition(fill.transition)
}
