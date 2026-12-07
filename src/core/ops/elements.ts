/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/elements: plan transformers for the element-level ops --
**  el.add (generate new elements) and el.rm (remove), plus img.prompts
**  (prompt-box overlays on picture placeholders) and meta.props; the
**  shared element lookup and overlap obstacles (el.set: core/ops/el-set).
*/

import { applyDesign, deckDesignStyle } from "../styles.js"
import { PptcError } from "../../infra/errors.js"
import type { Op } from "../../schema/ops.js"
import type { ElementSpec, RichText } from "../../schema/payloads.js"
import { seedPlaceholderName, type Frame, type ShapeInfo } from "../model.js"
import { textBox, type TextLayout } from "../geometry.js"
import { BAND_TYPES, dropEdits, dropSteps, fileStep, keyWithin, slideAddrOf, type BandType, type OpHandler, type PlanContext,
    type PlannedElement, type SlidePlanEntry } from "./registry.js"
import { bandOfKind, bandTag, entryLayout, existingShapes, layoutBand, resolveEntry } from "./fill-common.js"
import { addressPath, addressText, candidates, descendantsOf, editableShapes, liesIn, nameMatches, plannedOf, siblings, topPlanned,
    type Found } from "./address.js"
import { planGlue, planUnglue } from "./connectors.js"
import { dropAnimsOf, removedBy } from "./anim-seq.js"
import { dropIdleRippleHelpers, dropRingsOf } from "./ripple.js"

export { existingShapes }
import { lintElementOverlap, lintFontSize, lintGuides, richTextSizes, richTextToPlain, type LintWarning,
    type Obstacle, type SlideAddr } from "../lint.js"
import { nearestAspect } from "../describe/position.js"
import { layoutTable } from "../table-grid.js"
import { resolveTableStyle, unknownTableStyle, type DeckTableStyle } from "../table-styles.js"

/**  shape-name prefix of generated prompt boxes (removable via el.rm)  */
export const PROMPT_BOX_PREFIX = "PptcPromptBox"

/**  the frame of an element spec -- for a rotated element the axis-aligned
     box it covers (90/270 degrees swap width and height); null for
     connectors (line geometry) and for boxes without explicit extent
     (auto-height tables)  */
export const specFrame = (spec: ElementSpec): Frame | null =>
    spec.type === "connector" ? null : rotatedBox(spec.frame)

/**
 *  The axis-aligned box a rotated frame covers (90/270 degrees swap width
 *  and height).
 *
 *  @param f - the frame with its rotation in degrees
 *  @returns the covered box, null without explicit extent
 */
export const rotatedBox = (f: { x: number, y: number, w?: number | undefined, h?: number | undefined,
    rotation?: number | undefined }): Frame | null => {
    if (f.w === undefined || f.h === undefined)
        return null
    const rad = (f.rotation ?? 0) * Math.PI / 180
    const cos = Math.abs(Math.cos(rad))
    const sin = Math.abs(Math.sin(rad))
    const w = f.w * cos + f.h * sin
    const h = f.w * sin + f.h * cos
    return { x: f.x + (f.w - w) / 2, y: f.y + (f.h - h) / 2, w, h }
}

/**
 *  Warn when an element's planned frame is off the template's guides
 *  (W_OFF_GUIDE): only on a deck whose master has guides. A rotated
 *  element is checked by the box it covers, an auto-height table without
 *  its bottom edge. The callers exempt elements at the back, lines,
 *  connectors and prompt boxes.
 *
 *  @param ctx - the plan context
 *  @param name - display name of the element
 *  @param frame - its planned frame in inches
 *  @param slide - the slide address of the warning
 */
export const lintPlacement = (ctx: PlanContext, name: string, frame: { x: number, y: number,
    w?: number | undefined, h?: number | undefined, rotation?: number | undefined }, slide: SlideAddr): void => {
    if (ctx.grid === null)
        return
    const box = rotatedBox(frame) ?? ((frame.rotation ?? 0) === 0 ? frame : null)
    const warning = box === null ? null : lintGuides(name, box, ctx.grid, slide)
    if (warning !== null)
        ctx.plan.warnings.push(warning)
}

/**  check a table's merged cells and its per-column fields against its
     grid (E_SCHEMA): every row fills the columns of the first row, spans
     stay inside the table, `colWidths`/`colAlign` give one value per column  */
export const checkTable = (spec: Extract<ElementSpec, { type: "table" }>, name: string): void => {
    const rows: unknown[][] = [ ...(spec.data.headers !== undefined ? [ spec.data.headers ] : []), ...spec.data.rows ]
    const grid = layoutTable(rows)
    if (typeof grid === "string")
        throw new PptcError("E_SCHEMA", `table '${name}': ${grid}`)
    for (const field of [ "colWidths", "colAlign" ] as const) {
        const values = spec[field]
        if (values !== undefined && values.length !== grid.cols)
            throw new PptcError("E_SCHEMA",
                `table '${name}': '${field}' has ${values.length} value(s), the table has ${grid.cols} column(s)`)
    }
}

/**
 *  The GUID of a table's style (E_SCHEMA when neither built in nor the
 *  deck's).
 *
 *  @param style - the style as given (name or GUID)
 *  @param name - the table's name for messages
 *  @param styles - the table styles the deck defines
 *  @returns the style's GUID
 */
export const tableStyleId = (style: string, name: string, styles: DeckTableStyle[]): string => {
    const id = resolveTableStyle(style, styles)
    if (id === null)
        throw new PptcError("E_SCHEMA", `table '${name}': ${unknownTableStyle(style, styles)}`)
    return id
}

/**  every explicitly set font size (pt) an element carries, for the readability
     lint: textbox runs/paragraphs, shape/table/chart font sizes; empty when the
     element sets none (image/connector, or a spec that inherits template sizes)  */
const collectElementSizes = (spec: ElementSpec): number[] => {
    switch (spec.type) {
        case "textbox": return richTextSizes(spec.text)
        case "shape": return [ ...(spec.fontSize !== undefined ? [spec.fontSize] : []),
            ...(spec.text !== undefined ? richTextSizes(spec.text) : []) ]
        case "table": return [ ...(spec.data.style?.fontSize !== undefined ? [spec.data.style.fontSize] : []),
            ...[ ...(spec.data.headers ?? []), ...spec.data.rows.flat() ]
                .flatMap((cell) => typeof cell === "object" ? richTextSizes(cell.text) : []) ]
        case "chart": return spec.data.fontSize !== undefined ? [spec.data.fontSize] : []
        default: return []
    }
}

/**
 *  The frame an existing shape has after the frame edits planned for it so
 *  far (el.set), flat ones (a line's) included; null when neither the shape
 *  nor an edit gives one.
 *
 *  @param entry - the plan entry
 *  @param name - the full shape name
 *  @param frame - the shape's frame before the apply
 *  @returns the planned frame as the edits set it
 */
export const plannedExtent = (entry: SlidePlanEntry, name: string, frame: Frame | null): (Frame & { rotation?: number }) | null => {
    let f: { x: number, y: number, w: number, h: number, rotation?: number } | null = frame
    for (const edit of entry.edits)
        if (edit.name === name && edit.set.frame !== undefined) {
            const patch = edit.set.frame
            const base = f ?? { x: patch.x ?? 0, y: patch.y ?? 0, w: patch.w ?? 0, h: patch.h ?? 0 }
            f = { x: patch.x ?? base.x, y: patch.y ?? base.y, w: patch.w ?? base.w, h: patch.h ?? base.h,
                ...(patch.rotation ?? base.rotation) !== undefined && { rotation: patch.rotation ?? base.rotation } }
        }
    return f
}

/**
 *  The frame an existing shape has after the frame edits planned for it so
 *  far (el.set), null when neither the shape nor an edit gives one or it
 *  is flat.
 *
 *  @param entry - the plan entry
 *  @param name - the full shape name
 *  @param frame - the shape's frame before the apply
 *  @returns the planned frame (rotated: its axis-aligned box)
 */
export const plannedFrame = (entry: SlidePlanEntry, name: string, frame: Frame | null): Frame | null => {
    const f = plannedExtent(entry, name, frame)
    return f === null || f.w === 0 || f.h === 0 ? null : f.rotation === undefined ? f : rotatedBox(f)
}

/**
 *  Whether an element lies at the back after the stacking-order changes
 *  planned for it so far: its last placement or move is `back`.
 *
 *  @param entry - the plan entry
 *  @param target - a full shape name, or an element planned in the document
 *  @returns true when it lies behind every shape
 */
export const plannedAtBack = (entry: SlidePlanEntry, target: string | PlannedElement): boolean =>
    entry.zOrder.findLast((z) => z.target === target)?.zOrder === "back"

/**  whether rich text shows no text (empty or whitespace only)  */
export const blank = (text: RichText | undefined): boolean =>
    text === undefined || richTextToPlain(text).join("").trim() === ""

/**  whether a planned element is a plain panel: a textbox or autoshape
     without text  */
export const plainPanel = (spec: ElementSpec): boolean =>
    (spec.type === "shape" || spec.type === "textbox") && blank(spec.text)

/**
 *  Whether an existing non-placeholder textbox or autoshape carries no
 *  text after the el.set edits planned for it so far (a plain panel).
 *
 *  @param entry - the plan entry
 *  @param shape - the shape as read from the deck
 *  @returns true when it shows no text
 */
export const textless = (entry: SlidePlanEntry, shape: ShapeInfo): boolean => {
    if (shape.placeholderIdx !== null || (shape.type !== "shape" && shape.type !== "textbox"))
        return false
    const edit = entry.edits.findLast((e) => e.name === shape.name && e.set.text !== undefined)
    return edit !== undefined ? blank(edit.set.text) : (shape.text ?? "").trim() === ""
}

/**  whether an existing element shows text an element may cover: not a
     picture (placeholder), connector or prompt box, nor a textbox or
     autoshape without text (its text as el.set leaves it)  */
const showsText = (entry: SlidePlanEntry, found: Found): boolean => {
    const sh = found.shape
    return sh.placeholderKind !== "picture" && sh.type !== "picture" && sh.type !== "connector"
        && !found.name.startsWith(PROMPT_BOX_PREFIX) && !textless(entry, { ...sh, name: found.key })
}

/**  whether an element planned in the document shows text an element
     may cover: not a plain panel, picture, connector or prompt box  */
const plannedShowsText = (planned: PlannedElement): boolean =>
    !plainPanel(planned.spec) && planned.spec.type !== "image" && planned.spec.type !== "connector"
        && !(planned.name ?? "").startsWith(PROMPT_BOX_PREFIX)

/**  one element of a group that shows text: the element (an existing
     one as read, its name its key; a planned one's spec), which one it
     is (an existing one's key, a planned one), its address as messages
     show it and its frame on the slide as the document leaves it  */
interface TextPart {
    element: ShapeInfo | ElementSpec
    of: string | PlannedElement
    label: string
    frame: Frame
}

/**  one element of a chain of groups and their child: its key (null for
     a planned one, which no el.set edit names) and its frame as read  */
interface Link {
    key: string | null
    frame: Frame | null
}

/**
 *  The frame an element has on the slide after the frame edits planned so
 *  far for it and for the groups it lies in, in op order: each edit sets
 *  its element's frame and takes what lies in it along -- a child placed
 *  after its group moved keeps its place, one placed before moves with
 *  the group.
 *
 *  @param entry - the plan entry
 *  @param chain - the groups, outermost first, then the element
 *  @returns its frame (rotated: its axis-aligned box), null when it has
 *           none or a flat one
 */
const frameInGroups = (entry: SlidePlanEntry, chain: Link[]): Frame | null => {
    const now: ((Frame & { rotation?: number }) | null)[] = chain.map((link) => link.frame)
    for (const edit of entry.edits) {
        const at = chain.findIndex((link) => link.key !== null && link.key === edit.name)
        const patch = edit.set.frame
        if (at < 0 || patch === undefined)
            continue
        const from = now[at] ?? null
        const base = from ?? { x: patch.x ?? 0, y: patch.y ?? 0, w: patch.w ?? 0, h: patch.h ?? 0 }
        const to = { x: patch.x ?? base.x, y: patch.y ?? base.y, w: patch.w ?? base.w, h: patch.h ?? base.h,
            ...(patch.rotation ?? base.rotation) !== undefined && { rotation: patch.rotation ?? base.rotation } }
        if (from !== null && from.w !== 0 && from.h !== 0)
            for (let k = at + 1; k < now.length; k++) {
                const f = now[k] ?? null
                if (f !== null)
                    now[k] = { ...f, x: to.x + (f.x - from.x) * to.w / from.w, y: to.y + (f.y - from.y) * to.h / from.h,
                        w: f.w * to.w / from.w, h: f.h * to.h / from.h }
            }
        now[at] = to
    }
    const f = now.at(-1) ?? null
    return f === null || f.w === 0 || f.h === 0 ? null : f.rotation === undefined ? f : rotatedBox(f)
}

/**
 *  The elements of a group that show text, at every depth, with their
 *  frames on the slide as the document leaves them -- as the regroups of
 *  the document leave the group (a group it forms holds the planned
 *  elements it took), the removed ones left out. A group whose frame an
 *  el.set moved or resized takes its children along (those placed before
 *  it moved: `frameInGroups`); a turned or mirrored one does not map them
 *  plainly: null, its whole frame counts.
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @param group - the group
 *  @param frame - its frame as the document leaves it
 *  @param outer - the groups it lies in, outermost first
 *  @returns the elements, null when the whole frame counts
 */
const textParts = (entry: SlidePlanEntry, shapes: ShapeInfo[], group: Found, frame: Frame, outer: Link[] = []): TextPart[] | null => {
    const read = group.shape.frame
    const moved = read !== null && (read.x !== frame.x || read.y !== frame.y || read.w !== frame.w || read.h !== frame.h)
    if (moved && ((group.shape.rotation ?? 0) !== 0 || group.shape.flipH === true || group.shape.flipV === true || read.w === 0
        || read.h === 0))
        return null
    const chain = [ ...outer, { key: group.key, frame: read } ]
    const parts: TextPart[] = []
    for (const child of siblings(entry, shapes, group)) {
        const planned = plannedOf(child)
        if (planned !== null) {
            const f = specFrame(planned.spec)
            const at = f === null ? null : frameInGroups(entry, [ ...chain, { key: null, frame: f } ])
            if (at !== null && plannedShowsText(planned))
                parts.push({ element: planned.spec, of: planned, label: child.label, frame: at })
            continue
        }
        const f = frameInGroups(entry, [ ...chain, { key: child.key, frame: child.shape.frame } ])
        if (f === null || !showsText(entry, child))
            continue
        const whole = { element: { ...child.shape, name: child.key }, of: child.key, label: child.label, frame: f }
        const inner = child.shape.type === "group" ? textParts(entry, shapes, child, f, chain) : null
        parts.push(...inner === null ? [ whole ] : inner)
    }
    return parts
}

/**  text-bearing obstacles a new element must not cover: text placeholders
     (incl. footer/slide-number/date), textboxes and autoshapes with text,
     tables, charts and groups (by the frames of their elements that show
     text) -- existing or planned earlier, alike in one apply and across
     applies, as the regroups of the document leave the slide. Exempt are
     picture placeholders, pictures, lines and connectors, prompt boxes, a
     textbox or autoshape without text (a plain panel; its text as el.set
     leaves it) and an element placed or moved to the back so far in the
     document (a background panel lies behind every shape, text on it
     covers nothing). Frames planned by el.set count; `self` (the key of a
     top-level element, the name of a planned one) is left out -- for an
     element in the group `self` (`inner`: its key, or the planned
     element) the texts of the group's other elements count, by their
     addresses, not those of the element itself or what lies in it.  */
export const overlapObstacles = (ctx: PlanContext, entry: SlidePlanEntry, self: string | null = null,
    inner: string | PlannedElement | null = null): Obstacle[] => {
    const obstacles: Obstacle[] = []
    const layout = entryLayout(ctx, entry)
    const shapes = existingShapes(ctx, entry)
    if (layout !== null) {
        for (const ph of layout.placeholders) {
            const name = entry.source.kind === "seed" ? seedPlaceholderName(ph.idx)
                : shapes.find((sh) => sh.placeholderIdx === ph.idx)?.name ?? null
            const frame = name === null ? ph.frame : plannedFrame(entry, name, ph.frame)
            if (ph.kind !== "picture" && frame !== null && (name === null || (name !== self && !plannedAtBack(entry, name))))
                obstacles.push({ name: ph.name, frame })
        }
        for (const frame of layout.reserved)
            obstacles.push({ name: "footer/slide-number/date area", frame })
    }
    /*  the top-level elements as the regroups leave them, the removed
        ones left out  */
    for (const f of siblings(entry, shapes, null)) {
        const frame = plannedFrame(entry, f.key, f.shape.frame)
        if (frame !== null && f.key === self && inner !== null && f.shape.type === "group" && !plannedAtBack(entry, f.key)) {
            /*  the element's siblings in its group, at every depth  */
            const others = (textParts(entry, shapes, f, frame) ?? [])
                .filter((p) => typeof inner === "string" ? typeof p.of !== "string" || !keyWithin(p.of, inner) : p.of !== inner)
            obstacles.push(...others.map((p) => ({ name: p.label, frame: p.frame })))
            continue
        }
        if (frame === null || f.key === self || plannedOf(f) !== null || !showsText(entry, f) || plannedAtBack(entry, f.key))
            continue
        const parts = f.shape.type === "group" ? textParts(entry, shapes, f, frame) : null
        obstacles.push(...parts === null ? [ { name: f.name, frame } ] : parts.map((p) => ({ name: f.name, frame: p.frame })))
    }
    for (const planned of topPlanned(entry, shapes)) {
        const frame = specFrame(planned.spec)
        if (frame !== null && !plainPanel(planned.spec) && planned.spec.type !== "image" && !plannedAtBack(entry, planned)
            && (planned.name === null || (!planned.name.startsWith(PROMPT_BOX_PREFIX) && planned.name !== self)))
            obstacles.push({ name: planned.name ?? planned.spec.type, frame })
    }
    return obstacles
}

/**  one element of a slide's planned stacking order: an existing top-level
     shape (its full name), an element planned in the document, or the
     layout's copy of a footer-band placeholder a `band` step brings  */
type Stacked = string | PlannedElement | { band: BandType, name: string, frame: Frame | null }

/**
 *  The stacking order of a slide's elements after the steps planned so
 *  far, back to front: the existing top-level shapes as read, then the
 *  slide's steps replayed as the engine replays them -- removals, the
 *  footer-band placeholders set anew (the slide's own leaves, the
 *  layout's copy enters in front, in the order footer, slide number,
 *  date), the elements the document adds entering in front, the moves.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @returns the slide's elements, back to front
 */
const plannedStack = (ctx: PlanContext, entry: SlidePlanEntry): Stacked[] => {
    const shapes = existingShapes(ctx, entry)
    const order: Stacked[] = shapes.map((sh) => sh.name)
    const bands = new Map<BandType, Stacked>()
    const find = (target: string | PlannedElement, band: BandType | undefined): number =>
        order.indexOf(band !== undefined ? bands.get(band) ?? target : target)
    const move = (at: number, zOrder: string): void => {
        const item = order[at] as Stacked
        order.splice(at, 1)
        const to = zOrder === "front" ? order.length : zOrder === "back" ? 0
            : zOrder === "forward" ? Math.min(at + 1, order.length) : Math.max(at - 1, 0)
        order.splice(to, 0, item)
    }
    for (const step of entry.steps)
        switch (step.kind) {
            case "remove": {
                const at = find(step.name, step.band)
                if (at >= 0)
                    order.splice(at, 1)
                break
            }
            case "band": {
                /*  the layout's copy replaces the slide's own; without one
                    on the layout the slide keeps its own unless removed  */
                const slot = ctx.deck.layoutBands?.[entry.layoutIndex]?.find((b) => b.type === step.band)
                const copies = step.content !== false && slot !== undefined && layoutBand(ctx, entry, step.band)
                if (step.content !== false && !copies)
                    break
                const own = (item: Stacked): boolean => item === bands.get(step.band) || (typeof item === "string"
                    && bandOfKind(shapes.find((sh) => sh.name === item)?.placeholderKind ?? null) === step.band)
                for (let at = order.findIndex(own); at >= 0; at = order.findIndex(own))
                    order.splice(at, 1)
                bands.delete(step.band)
                if (slot !== undefined && copies) {
                    const copy = { band: step.band, name: slot.name, frame: slot.frame }
                    const later = order.findIndex((item) => [ ...bands ].some(([ type, b ]) => b === item
                        && BAND_TYPES.indexOf(type) > BAND_TYPES.indexOf(step.band)))
                    order.splice(later < 0 ? order.length : later, 0, copy)
                    bands.set(step.band, copy)
                }
                break
            }
            case "add":
                order.push(step.element)
                move(order.length - 1, step.zOrder)
                break
            case "zOrder": {
                const at = find(step.target, step.band)
                if (at >= 0)
                    move(at, step.zOrder)
                break
            }
            case "group": {
                /*  a group of top-level elements takes the place of the
                    frontmost one  */
                const ats = step.group.members.map((m) => order.indexOf(m)).filter((at) => at >= 0)
                if (ats.length === 0)
                    break
                const front = Math.max(...ats)
                order.splice(front, 1, step.group.key)
                for (const at of ats.filter((a) => a !== front).sort((a, b) => b - a))
                    order.splice(at, 1)
                break
            }
            case "ungroup": {
                const at = order.indexOf(step.target)
                if (at >= 0)
                    order.splice(at, 1, ...step.children)
                break
            }
            default:
                break
        }
    return order
}

/**  the existing elements at the top level of a slide as the document's
     regroups leave them, by key  */
const topByKey = (entry: SlidePlanEntry, shapes: ShapeInfo[]): Map<string, Found> =>
    new Map(siblings(entry, shapes, null, true).map((f) => [ f.key, f ]))

/**
 *  Overlap warnings for the elements lying over an element that shows
 *  text from now on (a panel el.set gives text): each one that covers it
 *  hides part of that text -- existing shapes and elements the document
 *  adds, in their planned stacking order. Lines, connectors and prompt
 *  boxes cover nothing.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param target - the element: a full shape name or a planned element
 *  @param name - its display name
 *  @param frame - its planned frame
 *  @param slide - the slide address of the warnings
 *  @returns one W_ELEMENT_OVERLAP per covering element
 */
export const coveringOverlaps = (ctx: PlanContext, entry: SlidePlanEntry, target: string | PlannedElement,
    name: string, frame: Frame, slide: SlideAddr): LintWarning[] => {
    const order = plannedStack(ctx, entry)
    const at = order.indexOf(target)
    const top = topByKey(entry, existingShapes(ctx, entry))
    const warnings: LintWarning[] = []
    for (const above of at < 0 ? [] : order.slice(at + 1)) {
        const sh = typeof above === "string" ? top.get(above)?.shape : undefined
        const cover = typeof above === "string" ? sh === undefined || sh.type === "connector" ? null : plannedFrame(entry, above, sh.frame)
            : "band" in above ? above.frame : specFrame(above.spec)
        const coverName = typeof above === "string" ? top.get(above)?.name ?? above : "band" in above ? above.name : above.name ?? above.spec.type
        if (cover === null || coverName.startsWith(PROMPT_BOX_PREFIX))
            continue
        const overlap = lintElementOverlap(coverName, cover, [ { name, frame } ], slide)
        if (overlap !== null)
            warnings.push(overlap)
    }
    return warnings
}

/**  whether a placeholder shows no text after the steps planned so far
     (its last fill or el.set text, else its text as read): an empty one
     shows nothing in the slide show  */
const emptyPlaceholder = (entry: SlidePlanEntry, sh: ShapeInfo): boolean => {
    const set = entry.steps.findLast((s) => (s.kind === "fill" && s.fill.phName === sh.name && s.fill.text !== undefined)
        || (s.kind === "edit" && s.edit.name === sh.name && s.edit.set.text !== undefined))
    const text = set?.kind === "fill" ? set.fill.text : set?.kind === "edit" ? set.edit.set.text : undefined
    return text !== undefined ? blank(text) : (sh.text ?? "").trim() === ""
}

/**  the inner margins of a box (inches): its own, else PowerPoint's  */
const insetOf = (margin: number | [ number, number, number, number ] | undefined): TextLayout["inset"] =>
    margin === undefined ? [ 0.1, 0.05, 0.1, 0.05 ] : typeof margin === "number" ? [ margin, margin, margin, margin ] : margin

/**  the largest font size of a text (pt): its runs', the element's, else
     18 pt  */
const sizeOf = (text: RichText, size: number | undefined): number => Math.max(size ?? 18, ...richTextSizes(text))

/**
 *  The box the text of an element takes in its frame (inches), estimated
 *  as the engine estimates it (`textBox`): a textbox's or autoshape's text
 *  by its paragraphs, font size, anchoring, alignment and margins -- an
 *  existing one's largest font size and its paragraphs' alignment as the
 *  engine reads them (`textFacts`), its text as an el.set planned so far
 *  sets it (then its alignment unknown: the whole inner width). The whole
 *  frame counts for anything else -- a placeholder (its formats
 *  inherited), a table or chart, vertical text, text columns (a group's
 *  elements count each by its own: `textParts`).
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param below - the element: an existing shape or a planned spec
 *  @param box - its frame
 *  @returns the box of its text, null when it shows none
 */
const textArea = (ctx: PlanContext, entry: SlidePlanEntry, below: ShapeInfo | ElementSpec, box: Frame): Frame | null => {
    if ("id" in below) {
        if (below.placeholderIdx !== null || (below.type !== "shape" && below.type !== "textbox") || below.textDirection !== undefined
            || (below.columns ?? 1) > 1)
            return box
        const set = entry.edits.findLast((e) => e.name === below.name && e.set.text !== undefined)?.set.text
        const part = entry.source.kind === "self" ? entry.source.part : null
        const facts = set !== undefined ? undefined : ctx.deck.slides.find((s) => s.part === part)?.textFacts?.[below.id]
        const text = set ?? below.text ?? ""
        return textBox(box, { lines: richTextToPlain(text), sizePt: facts?.sizePt ?? sizeOf(text, below.fontSize),
            anchor: below.valign ?? "top", align: facts?.align ?? null, inset: insetOf(below.margin) }, 1 / 72)
    }
    if ((below.type !== "shape" && below.type !== "textbox") || below.text === undefined || below.textDirection !== undefined
        || (below.columns ?? 1) > 1)
        return box
    const own = below.type === "shape" ? "center" : "left"
    const aligns = new Set(typeof below.text === "string" ? [ own ] : below.text.map((p) => p.alignment ?? own))
    const align = aligns.size === 1 ? [ ...aligns ][0] as string : null
    return textBox(box, { lines: richTextToPlain(below.text), sizePt: sizeOf(below.text, below.type === "shape" ? below.fontSize : undefined),
        anchor: below.valign ?? (below.type === "shape" ? "middle" : "top"),
        align: align === "left" || align === "center" || align === "right" ? align : null, inset: insetOf(below.margin) }, 1 / 72)
}

/**
 *  The text-bearing elements lying under an element after the steps
 *  planned so far -- below it in the stacking order and overlapping the
 *  box of their text (`textArea`): text placeholders (a footer-band copy
 *  too), textboxes and autoshapes with text, tables, charts and groups
 *  (the boxes of their elements' texts);
 *  prompt boxes, lines and connectors, pictures and plain panels show
 *  none.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param target - the element: a top-level shape's full name or a
 *                  planned element
 *  @param frame - its planned frame
 *  @returns the names of the elements whose text it covers
 */
export const coveredText = (ctx: PlanContext, entry: SlidePlanEntry, target: string | PlannedElement, frame: Frame): string[] => {
    const order = plannedStack(ctx, entry)
    const at = order.indexOf(target)
    const top = topByKey(entry, existingShapes(ctx, entry))
    const layout = entryLayout(ctx, entry)
    const covered: string[] = []
    for (const below of at < 0 ? [] : order.slice(0, at)) {
        let name: string
        let boxes: (Frame | null)[]
        if (typeof below === "string") {
            const found = top.get(below)
            const sh = found?.shape
            if (found === undefined || sh === undefined || [ "picture", "connector", "other" ].includes(sh.type)
                || sh.placeholderKind === "picture" || textless(entry, sh) || below.startsWith(PROMPT_BOX_PREFIX)
                || (sh.type === "placeholder" && emptyPlaceholder(entry, sh)))
                continue
            const inherited = sh.placeholderIdx === null ? null
                : layout?.placeholders.find((ph) => ph.idx === sh.placeholderIdx)?.frame ?? null
            name = found.name
            const frame = plannedFrame(entry, below, sh.frame ?? inherited)
            /*  a group's text: the boxes of its elements' texts  */
            const parts = frame === null || sh.type !== "group" ? null : textParts(entry, existingShapes(ctx, entry), found, frame)
            boxes = frame === null ? [] : parts === null ? [ textArea(ctx, entry, sh, frame) ]
                : parts.filter((p) => !("id" in p.element) || p.element.type !== "other")
                    .map((p) => textArea(ctx, entry, p.element, p.frame))
        }
        else if ("band" in below) {
            name = below.name
            boxes = [ below.frame ]
        }
        else {
            if (plainPanel(below.spec) || below.spec.type === "image" || (below.name ?? "").startsWith(PROMPT_BOX_PREFIX))
                continue
            name = below.name ?? below.spec.type
            const frame = specFrame(below.spec)
            boxes = frame === null ? [] : [ textArea(ctx, entry, below.spec, frame) ]
        }
        if (boxes.some((box) => box !== null
            && lintElementOverlap("", frame, [ { name, frame: box } ], { id: null, index: 0, title: null }) !== null))
            covered.push(name)
    }
    return covered
}

/**  op handler: el.add  */
export const elAdd: OpHandler<Extract<Op, { op: "el.add" }>> = {
    name: "el.add",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        for (const spec of op.elements) {
            const frame = specFrame(spec)
            const name = spec.name ?? spec.type
            /*  a design style becomes the fields it stands for; a new
                shape without one takes the deck's default style  */
            const style = "style" in spec && spec.type !== "table" ? spec.style
                : spec.type === "shape" && spec.shape !== "line" && !name.startsWith(PROMPT_BOX_PREFIX)
                    ? deckDesignStyle(ctx.plan.customProps, ctx.deck.customProps) : undefined
            applyDesign(spec, style, name)
            if (spec.type === "table") {
                checkTable(spec, name)
                if (spec.style !== undefined)
                    spec.style = tableStyleId(spec.style, name, ctx.deck.tableStyles ?? [])
            }
            /*  prompt boxes are exempt from both checks -- they overlay picture
                placeholders by design and their footer-scale caption is intentional  */
            if (!name.startsWith(PROMPT_BOX_PREFIX)) {
                const slideAddr = slideAddrOf(ctx, entry)
                /*  warn when the new element covers a text-bearing shape --
                    one sent to the back lies behind every shape  */
                if (frame !== null && spec.zOrder !== "back") {
                    const overlap = lintElementOverlap(name, frame, overlapObstacles(ctx, entry), slideAddr)
                    if (overlap !== null)
                        ctx.plan.warnings.push(overlap)
                }
                /*  warn when an edge is off the template's guides -- a
                    background panel or picture may bleed, a line or
                    connector runs between other elements  */
                if (spec.type !== "connector" && !(spec.type === "shape" && spec.shape === "line")
                    && spec.zOrder !== "back")
                    lintPlacement(ctx, name, spec.frame, slideAddr)
                /*  warn when any run/element font is below the readability floor  */
                const tooSmall = lintFontSize({ element: name }, collectElementSizes(spec), ctx.minFontPt, slideAddr)
                if (tooSmall !== null)
                    ctx.plan.warnings.push(tooSmall)
            }
            /*  a Morph name (`!!`) is written as given: it must be the
                slide's only element of that name  */
            if (spec.name?.startsWith("!!") === true) {
                const taken = [ ...siblings(entry, editableShapes(ctx, entry), null).map((f) => f.name),
                    ...entry.elements.map((e) => e.rename ?? e.name ?? "") ].filter((n) => n === spec.name)
                if (taken.length > 0)
                    throw new PptcError("E_ADDR_AMBIGUOUS", `the slide has an element named '${spec.name}' already -- a Morph name `
                        + "(!!) is the slide's only element of its name: choose another one", { conflicts: taken })
            }
            /*  a connector's glued ends: the elements they glue to  */
            const glue = spec.type === "connector" ? planGlue(ctx, entry, name, spec) : undefined
            /*  a new element goes to the front, then where its zOrder says  */
            fileStep(entry, { kind: "add", element: { name: spec.name ?? null, spec, ...glue !== undefined && { glue } },
                zOrder: spec.zOrder ?? "front" })
        }
    }
}

/**  whether a key is a group the document forms (`el.group`)  */
export const formedGroup = (key: string): boolean => key.startsWith("\u0002group:")

/**
 *  Remove elements of a slide: existing ones (by key, what lies in them
 *  along) and planned ones (cancelled with their stacking moves). A group
 *  the document forms goes as its members: its group step and the steps
 *  addressing it go, each member is removed as if addressed itself -- the
 *  same slide comes out. A removed element leaves every group it was to
 *  join, and the guard's ids of the regroups. The glued connectors
 *  unglue, the effects of what goes and the sequences it triggers go.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @param found - the existing elements (and formed groups) removed
 *  @param cancel - the planned elements cancelled
 *  @param top - whether the elements lie at the top level
 */
const removeElements = (ctx: PlanContext, entry: SlidePlanEntry, shapes: ShapeInfo[], found: Found[], cancel: PlannedElement[],
    top: boolean): void => {
    const existing: Found[] = []
    const planned = [ ...cancel ]
    const formed: string[] = []
    const expand = (f: Found): void => {
        const p = plannedOf(f)
        if (p !== null)
            planned.push(p)
        else if (formedGroup(f.key)) {
            formed.push(f.key)
            siblings(entry, shapes, f).forEach(expand)
        }
        else
            existing.push(f)
    }
    found.forEach(expand)
    /*  a group formed in an existing element that goes, or a planned
        element in it, goes with it: its steps go  */
    for (const f of [ ...existing ])
        for (const inner of descendantsOf(entry, shapes, f)) {
            const p = plannedOf(inner)
            if (p !== null)
                planned.push(p)
            else if (formedGroup(inner.key))
                formed.push(inner.key)
        }
    const keys = existing.map((f) => f.key)
    const gone = (m: string | PlannedElement): boolean => typeof m === "string" ? keys.some((k) => keyWithin(m, k)) : planned.includes(m)
    planUnglue(ctx, entry, { keys: [ ...keys, ...formed ], planned }, slideAddrOf(ctx, entry))
    /*  the effects of what goes, and the sequences it triggers -- a
        packet's rings along  */
    dropAnimsOf(entry, removedBy([ ...keys, ...formed ], planned))
    dropRingsOf(ctx, entry, removedBy([ ...keys, ...formed ], planned))
    dropSteps(entry, (s) => (s.kind === "add" && planned.includes(s.element))
        || ((s.kind === "zOrder" || s.kind === "route") && typeof s.target !== "string" && planned.includes(s.target))
        || (s.kind === "group" && formed.includes(s.group.key))
        /*  a regroup inside an element that goes: the removal comes first  */
        || (s.kind === "ungroup" && (gone(s.target) || formed.some((g) => liesIn(entry, shapes, s.target, g)))))
    for (const key of formed)
        dropEdits(entry, key)

    /*  what goes leaves the groups it was to join; its ids (and those in
        it) leave the regroups the guard checks  */
    const ids = new Set(existing.flatMap((f) => [ f, ...descendantsOf(entry, shapes, f) ]).map((f) => f.shape.id).filter((id) => id > 0))
    for (const step of entry.steps)
        if (step.kind === "group") {
            step.group.members = step.group.members.filter((m) => !gone(m))
            step.group.ids = step.group.ids.filter((id) => !ids.has(id))
        }
        else if (step.kind === "ungroup")
            step.ids = step.ids.filter((id) => !ids.has(id))
    for (const f of existing) {
        const band = top ? bandTag(entry, f.shape) : undefined
        fileStep(entry, { kind: "remove", name: f.key, ...band !== undefined && { band } })
        dropEdits(entry, f.key)
    }
    /*  a ring helper left without rings goes too  */
    dropIdleRippleHelpers(ctx, entry)
}

/**  op handler: el.rm  */
export const elRm: OpHandler<Extract<Op, { op: "el.rm" }>> = {
    name: "el.rm",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const shapes = existingShapes(ctx, entry)
        const path = addressPath(op.name)
        const last = path[path.length - 1] as string
        /*  cancel elements generated earlier in the same run, with their
            stacking moves (at the top level; in a group the document
            forms by its path)  */
        const cancel = path.length > 1 ? [] : topPlanned(entry, shapes).filter((e) => e.name !== null && nameMatches(e.name, last))
        /*  remove all matching existing elements (full names, incl. UUID
            suffix; in a group by its path); at the top level a removed
            element matches again (nothing more to do)  */
        const { list, parent } = path.length > 1 ? candidates(entry, shapes, op.name)
            : { list: siblings(entry, shapes, null, true), parent: null }
        const matches = list.filter((f) => nameMatches(f.name, last))
        if (cancel.length === 0 && matches.length === 0)
            throw new PptcError("E_ADDR_NOTFOUND", parent === null ? `slide has no element named '${last}'`
                : `group '${parent.label}' has no element named '${last}'`, { available: list.map((f) => f.name) })
        /*  a group keeps at least one element  */
        if (parent !== null && matches.length === list.length && matches.length > 0)
            throw new PptcError("E_SCHEMA", `'${addressText(op.name)}' would leave group '${parent.label}' empty -- `
                + `remove the group itself (el.rm '${parent.name}')`)
        removeElements(ctx, entry, shapes, matches, cancel, parent === null)
    }
}

/**  visual style of prompt boxes (light yellow, accent border)  */
const PROMPT_FILL = "FFFBE6"
const PROMPT_BORDER = "C00000"

/**  op handler: img.prompts  */
export const imgPrompts: OpHandler<Extract<Op, { op: "img.prompts" }>> = {
    name: "img.prompts",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const layout = entryLayout(ctx, entry)
        if (layout === null)
            throw new PptcError("E_ADDR_NOTFOUND",
                "cannot place prompt boxes: the slide's layout is unknown")
        const pics = layout.placeholders.filter((p) => p.kind === "picture" && p.frame !== null)
        if (pics.length === 0)
            throw new PptcError("E_ADDR_NOTFOUND",
                `layout '${layout.name}' has no picture placeholders`)
        const promptFor = (idx: number): string | null =>
            typeof op.prompts === "string" ? op.prompts : op.prompts[String(idx)] ?? null
        for (const pic of pics) {
            const text = promptFor(pic.idx)
            if (text === null)
                continue
            const frame = pic.frame as { x: number, y: number, w: number, h: number }
            const aspect = nearestAspect(frame)
            const spec: ElementSpec = {
                type: "textbox",
                frame: { x: frame.x, y: frame.y, w: Math.max(frame.w * 0.5, 2), h: Math.max(frame.h * 0.4, 0.8) },
                text: [
                    { text: `IMAGE PROMPT · ${aspect}`, bold: true, size: 9, color: PROMPT_BORDER },
                    { text, size: 9, color: "4A4A4A" }
                ],
                fill: PROMPT_FILL,
                border: PROMPT_BORDER,
                borderPt: 1
            }
            fileStep(entry, { kind: "add", element: { name: `${PROMPT_BOX_PREFIX}-${pic.idx}`, spec }, zOrder: "front" })
        }
    }
}

/**  op handler: meta.props -- core fields patch `plan.props`, the `custom`
     map patches `plan.customProps` (written to docProps/custom.xml)  */
export const metaProps: OpHandler<Extract<Op, { op: "meta.props" }>> = {
    name: "meta.props",
    plan(ctx, op): void {
        const { custom, ...core } = op.set
        const coreEntries = Object.entries(core).filter(([, v]) => v !== undefined)
        if (coreEntries.length > 0) {
            const patch: Record<string, string> = { ...(ctx.plan.props ?? {}) }
            for (const [key, value] of coreEntries)
                patch[key] = value as string
            ctx.plan.props = patch
        }
        if (custom !== undefined) {
            const patch: Record<string, string> = { ...(ctx.plan.customProps ?? {}) }
            for (const [key, value] of Object.entries(custom))
                patch[key] = value
            ctx.plan.customProps = patch
        }
    }
}
