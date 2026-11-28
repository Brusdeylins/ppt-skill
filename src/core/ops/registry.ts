/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/registry: the op contract and the mutation plan model. Every op
**  is a pure plan transformer: it validates its input against the current
**  virtual deck and rewrites the planned slide list. The engine session later
**  interprets the finished plan in one pass -- ops never touch files.
*/

import { PptcError } from "../../infra/errors.js"
import type { ElSetOp, Op } from "../../schema/ops.js"
import type { ElementSpec, RichText, ZOrder } from "../../schema/payloads.js"
import type { DeckState, Frame, Layout, ShapeInfo, SlideSlot, TemplateInfo } from "../model.js"
import type { GuideGrid, LintWarning, SlideAddr } from "../lint.js"
import type { SelectableSlide } from "../selector.js"

/**  one planned placeholder fill on a slide  */
export interface PlannedFill {
    /**  OOXML placeholder idx  */
    phIdx: number
    /**  shape name used to address the placeholder in the engine  */
    phName: string
    /**  text content to write  */
    text?: RichText
    /**  image file to insert into a picture placeholder  */
    image?: string
    /**  how the image takes the placeholder frame (default `crop`); the
         frame itself never changes  */
    fit?: "crop" | "contain" | "stretch"
    /**  geometry of the placeholder (for image insertion), inches  */
    frame?: { x: number, y: number, w: number, h: number }
    /**  append to existing content instead of replacing  */
    append: boolean
}

/**  one element to generate on a slide, optionally named  */
export interface PlannedElement {
    /**  shape name assigned to the generated object, null for default  */
    name: string | null
    /**  validated element payload  */
    spec: ElementSpec
}

/**  one change of the stacking order on a slide, applied in op order
     after the generated elements are in place: an existing top-level
     shape (by its full name) or an element planned in the document  */
export interface PlannedZOrder {
    /**  the element: a shape name, or the planned element itself  */
    target: string | PlannedElement
    /**  where it moves  */
    zOrder: ZOrder
    /**  el.add's placement: the element goes to the front first  */
    add: boolean
}

/**  the changes of one el.set on an existing element (a top-level
     shape): every field of the op but its address. A frame patch of a
     placeholder that inherits its frame carries all four of x, y, w, h.  */
export type ElementPatch = Omit<ElSetOp, "op" | "slide" | "name">

/**  one el.set on an existing element, applied in op order after the
     slide's placeholder fills  */
export interface PlannedEdit {
    /**  full shape name of the element  */
    name: string
    /**  what changes  */
    set: ElementPatch
}

/**  one text.replace as the engine applies it to the content a slide
     carries before the apply (planned content is replaced while planning)  */
export interface PlannedReplace {
    /**  position of the op in the ops document  */
    op: number
    /**  the plain text to find and its replacement  */
    find: string
    replace: string
    /**  match case exactly, match whole words only  */
    matchCase: boolean
    wholeWord: boolean
    /**  also the speaker notes  */
    notes: boolean
    /**  top-level shapes whose original text the op does not see (an
         earlier op replaced their text or removed them); `@ftr`, `@sldNum`
         and `@dt` stand for the footer, slide-number and date placeholders
         an earlier op set  */
    skip: string[]
    /**  table cells whose original text an earlier el.set replaced or
         removed (`col` -1: the whole row, `row` -1: the whole column), by
         their position before the apply  */
    skipCells: { name: string, row: number, col: number }[]
}

/**  what one layout change does to one top-level placeholder of the
     slide (in document order, as the engine finds them at that step)  */
export interface RelayoutAction {
    /**  the shape name (checked by the engine)  */
    name: string
    /**  `retarget`: it takes the placeholder of the new layout (`type`,
         `idx`); `orphan`: it keeps its content without a counterpart on
         the new layout (`idx` fresh when the layout uses its own);
         `remove`: an empty one without counterpart goes; `keep`: no
         change (an element an earlier op removes)  */
    action: "retarget" | "orphan" | "remove" | "keep"
    /**  the OOXML placeholder type and idx it carries afterwards  */
    type: string
    idx: number
    /**  its frame afterwards: `inherit` drops its own (it takes the new
         layout's), a frame in inches is written (a picture re-cropped to
         it), null leaves it as it is  */
    frame: Frame | "inherit" | null
    /**  its new shape name: pptc's own `PptcPh-<idx>` follows the new idx
         (when free); absent when the name stays  */
    rename?: string
}

/**  one layout change of a slide (slide.fill `layout`), applied before
     every other edit of the slide  */
export interface PlannedRelayout {
    /**  the layout index the slide takes  */
    layoutIndex: number
    /**  one action per top-level placeholder of the slide at this step  */
    actions: RelayoutAction[]
    /**  placeholders of the new layout the slide lacks, instantiated
         empty (the footer band excepted), with their shape names  */
    create: { idx: number, name: string }[]
}

/**  the layout changes of a kept slide and the read model they leave:
     the slide's placeholders in document order and its shapes  */
export interface RelayoutPlan {
    /**  the changes in op order  */
    steps: PlannedRelayout[]
    /**  the top-level placeholders as the engine finds them after the
         steps (an element an op removes, `removeNames`, still counts: the
         engine removes it after the layout changes)  */
    slots: SlideSlot[]
    /**  the slide's shapes as the plan sees them after the steps  */
    shapes: ShapeInfo[]
}

/**  one PowerPoint section of the planned deck; its slides are the plan
     entries that name it (contiguous, in section order)  */
export interface PlannedSection {
    /**  section name, unique in the plan  */
    name: string
    /**  section id (GUID) of an existing section, null for a new one  */
    id: string | null
}

/**  the planned future of one output slide  */
export interface SlidePlanEntry {
    /**  where the slide content comes from  */
    source: { kind: "self", part: string } | { kind: "seed", layoutIndex: number }
    /**  virtual id during planning: real sldId for kept slides, negative for new  */
    virtualId: number
    /**  tracked title (for title: selectors within the same ops document)  */
    title: string | null
    /**  layout index the slide uses (-1 when unknown)  */
    layoutIndex: number
    /**  placeholder fills to apply  */
    fills: PlannedFill[]
    /**  speaker notes to set, null = leave untouched  */
    notes: string | null
    /**  footer text to set, null = leave untouched  */
    footer: string | null
    /**  solid background color (RRGGBB), null = leave untouched  */
    background: string | null
    /**  whether the output slide is hidden ("Hide Slide", `show="0"`). Kept
         slides inherit the source slide's state; new slides default visible  */
    hidden: boolean
    /**  elements to generate via PptxGenJS  */
    elements: PlannedElement[]
    /**  show (true) or remove (false) the slide number, null = leave untouched  */
    slideNumber: boolean | null
    /**  show (true) or remove (false) the date, null = leave untouched  */
    date: boolean | null
    /**  el.set changes of existing elements, in op order  */
    edits: PlannedEdit[]
    /**  stacking-order changes (el.add placements, el.set zOrder), in op
         order  */
    zOrder: PlannedZOrder[]
    /**  existing elements to remove, by shape name  */
    removeNames: string[]
    /**  text.replace ops on the slide's existing content, in op order  */
    replaces: PlannedReplace[]
    /**  replacements text.replace ops made in the slide's planned content
         (fills, el.set texts, elements, footer, notes), per op  */
    replaced: { op: number, count: number }[]
    /**  the section the slide belongs to once the plan models sections
         (`MutationPlan.sections` not null), null otherwise  */
    section: PlannedSection | null
    /**  layout changes of a kept slide (slide.fill `layout`), null when
         the slide keeps its layout  */
    relayout: RelayoutPlan | null
}

/**
 *  Create a fresh plan entry with all mutation fields at their defaults.
 *
 *  @param source - where the slide content comes from
 *  @param virtualId - virtual id during planning
 *  @param title - tracked slide title, null when unknown
 *  @param layoutIndex - layout index the slide uses (-1 when unknown)
 *  @param hidden - initial hidden state (kept slides inherit it; defaults to
 *                  false for new slides)
 *  @returns a plan entry with empty work lists
 */
export const newPlanEntry = (
    source: SlidePlanEntry["source"],
    virtualId: number,
    title: string | null,
    layoutIndex: number,
    hidden = false
): SlidePlanEntry => ({
    source,
    virtualId,
    title,
    layoutIndex,
    fills: [],
    notes: null,
    footer: null,
    background: null,
    hidden,
    slideNumber: null,
    date: null,
    elements: [],
    edits: [],
    zOrder: [],
    removeNames: [],
    replaces: [],
    replaced: [],
    section: null,
    relayout: null
})

/**
 *  Drop every el.set edit and stacking move planned so far for an
 *  existing element (it is removed: el.rm, or a footer-band placeholder
 *  turned off).
 *
 *  @param entry - the plan entry
 *  @param name - the full shape name
 */
export const dropEdits = (entry: SlidePlanEntry, name: string): void => {
    entry.edits = entry.edits.filter((e) => e.name !== name)
    entry.zOrder = entry.zOrder.filter((z) => z.target !== name)
}

/**
 *  Drop the text of the el.set edits planned so far for an existing
 *  element whose text a later op replaces (a slide.fill of the
 *  placeholder, a footer-band placeholder set anew); an edit left
 *  without changes goes.
 *
 *  @param entry - the plan entry
 *  @param name - the full shape name
 *  @returns whether an edit's text was dropped
 */
export const supersedeText = (entry: SlidePlanEntry, name: string): boolean => {
    let dropped = false
    for (const edit of entry.edits)
        if (edit.name === name && edit.set.text !== undefined) {
            delete edit.set.text
            dropped = true
        }
    entry.edits = entry.edits.filter((e) => Object.values(e.set).some((v) => v !== undefined))
    return dropped
}

/**  the complete mutation plan an apply run executes  */
export interface MutationPlan {
    /**  output slides in final order  */
    entries: SlidePlanEntry[]
    /**  document core-property patch, null when untouched  */
    props: Record<string, string> | null
    /**  custom document-property patch (name→value), null when untouched  */
    customProps: Record<string, string> | null
    /**  lint findings collected during planning  */
    warnings: LintWarning[]
    /**  refs declared by ops, mapped to their entry  */
    refs: Map<string, SlidePlanEntry>
    /**  the sections in deck order once a section op or field touched
         them (every entry then names its section, an empty list removes
         all sections); null leaves the deck's sections to the engine,
         which keeps them in step with the slide list  */
    sections: PlannedSection[] | null
    /**  slide-link targets (`slide:SEL` of a hyperlink) resolved against
         the plan after the whole document  */
    links: Map<string, SlidePlanEntry>
}

/**  shared mutable state all op transformers operate on  */
export interface PlanContext {
    /**  the evolving plan  */
    plan: MutationPlan
    /**  read model of the deck as it exists on disk  */
    deck: DeckState
    /**  layouts of the deck itself (for fills on existing slides)  */
    deckLayouts: Layout[]
    /**  resolved template info, null when no --template was given  */
    template: TemplateInfo | null
    /**  next virtual id for newly created slides (negative, decreasing)  */
    nextVirtualId: number
    /**  font-size floor in pt for the readability lint (0 disables)  */
    minFontPt: number
    /**  the deck's guides and content area for the guide lint, null when
         its master has no guides  */
    grid: GuideGrid | null
    /**  position of the op being planned in the ops document  */
    opIndex: number
}

/**  slide address of a plan entry as reported on lint findings; owns the
     virtualId-is-real-id-only-when-positive convention  */
export const slideAddrOf = (ctx: PlanContext, entry: SlidePlanEntry): SlideAddr => ({
    id: entry.virtualId > 0 ? entry.virtualId : null,
    index: ctx.plan.entries.indexOf(entry),
    title: entry.title
})

/**  contract every op module fulfills  */
export interface OpHandler<T extends Op = Op> {
    /**  op discriminator, e.g. "slide.fill"  */
    name: T["op"]
    /**
     *  Rewrite the plan according to one op.
     *
     *  @param ctx - shared planning context
     *  @param op - the validated op payload
     */
    plan(ctx: PlanContext, op: T): void
}

/**
 *  View the current entries as selectable slides (selector resolution).
 *
 *  @param ctx - planning context
 *  @returns selectable view in current plan order
 */
export const selectableEntries = (ctx: PlanContext): (SelectableSlide & { entry: SlidePlanEntry })[] =>
    ctx.plan.entries.map((entry, index) => ({
        id: entry.virtualId,
        index,
        title: entry.title,
        entry
    }))

/**
 *  Register a document-local ref against a plan entry, rejecting duplicates.
 *
 *  @param ctx - planning context
 *  @param ref - the ref name, or undefined when the op declares none
 *  @param entry - the plan entry the ref points at
 *  @throws PptcError E_SCHEMA on a duplicate ref
 */
export const registerRef = (ctx: PlanContext, ref: string | undefined, entry: SlidePlanEntry): void => {
    if (ref === undefined)
        return
    if (ctx.plan.refs.has(ref))
        throw new PptcError("E_SCHEMA", `duplicate ref '${ref}' in ops document`)
    ctx.plan.refs.set(ref, entry)
}
