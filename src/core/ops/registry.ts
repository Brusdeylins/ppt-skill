/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/registry: the op contract and the mutation plan model. Every op
**  is a pure plan transformer: it validates its input against the current
**  virtual deck and rewrites the planned slide list; the work on a slide is
**  one step list both the planner's model and the engine replay in order.
**  The engine session later interprets the finished plan in one pass --
**  ops never touch files.
*/

import { randomUUID } from "node:crypto"
import { PptcError } from "../../infra/errors.js"
import type { ElSetOp, Op } from "../../schema/ops.js"
import type { AnimType, ConnectorSide, Ease, ElementSpec, RichText, ZOrder } from "../../schema/payloads.js"
import type { BandType, DeckState, Frame, Layout, ShapeInfo, SlideSlot, TemplateInfo } from "../model.js"
import type { GuideGrid, LintWarning, SlideAddr } from "../lint.js"
import type { SelectableSlide } from "../selector.js"
import type { MorphReport } from "./morph.js"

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
    /**  a crop's focus: the point of the image (0..1) that stays visible  */
    focus?: { x: number, y: number }
    /**  geometry of the placeholder (for image insertion), inches  */
    frame?: { x: number, y: number, w: number, h: number }
    /**  append to existing content instead of replacing  */
    append: boolean
}

/**  a slide's own background as an op sets it: a colour, a picture (its
     fit and crop focus -- null: the centre), a gradient (stops with
     their positions in percent), or none (`layout`: the layout's shows) */
export type PlannedBackground =
    | { kind: "color", color: string }
    | { kind: "image", image: string, fit: "crop" | "stretch" | "tile", focus: { x: number, y: number } | null }
    | { kind: "gradient", stops: { color: string, pos: number, transparency?: number | undefined }[], type: "linear" | "radial", angle: number }
    | { kind: "layout" }

/**  one end of a connector planned in the document, glued to an element:
     an existing one (its key) or one planned before it  */
export interface PlannedGlue {
    /**  the element: the key of an existing shape (`elementKey`) or the
         planned element itself  */
    target: string | PlannedElement
    /**  the side of its connection site (`auto`: the side facing the
         other end, chosen by the engine)  */
    side: ConnectorSide
}

/**  one element to generate on a slide, optionally named  */
export interface PlannedElement {
    /**  shape name assigned to the generated object, null for default  */
    name: string | null
    /**  validated element payload  */
    spec: ElementSpec
    /**  a connector's glued ends  */
    glue?: { from?: PlannedGlue, to?: PlannedGlue }
    /**  the exact shape name an el.set `rename` gave it (no generated
         suffix)  */
    rename?: string
    /**  the generated suffix of its name, fixed when a copy of its slide
         is planned (slide.copy, slide.morph): the copy's element carries
         the same name, as PowerPoint's duplicate does (Morph pairs them)  */
    uid?: string
}

/**  a slide's transition as an op sets it: `none` removes it; `set`
     writes the catalogue's transition (type, option) with its duration
     in seconds (null: the transition's own) and its advance (on click,
     after seconds -- null: no time)  */
export type PlannedTransition =
    | { kind: "none" }
    | { kind: "set", type: string, dir: string, duration: number | null, click: boolean, after: number | null }

/**  an element an animation names: an existing one by its key
     (`elementKey`), or one planned in the document  */
export type AnimElement = string | PlannedElement

/**  the part of an element an animation step animates  */
export type AnimPart = { paragraph: number | [ number, number ] | "each" } | { series: number } | { category: number }

/**  one effect an animation op plans (an anim.add, a step of anim.set):
     its target resolved, its effect checked against the catalogue  */
export interface PlannedAnimStep {
    /**  the element and, for an existing one, its shape id before the
         apply (absent on a new slide)  */
    target: AnimElement
    id?: number
    /**  the element's address as messages show it  */
    label: string
    /**  the part of it, null for the whole element  */
    part: AnimPart | null
    type: AnimType
    effect: string
    /**  the option, "" for an effect without one  */
    dir: string
    start: "click" | "with" | "after"
    /**  seconds; duration null: the effect's own  */
    delay: number
    duration: number | null
    repeat: number | "indefinite" | null
    rewind: boolean
    autoReverse: boolean
    color: string | null
    amount: number | null
    path: string | null
    /**  how a motion path moves (absent: the catalogue effect's own --
         smooth start and end)  */
    ease?: Ease
    /**  a move of anim.explain (a motion path, `path` null): the engine
         draws its path from the slide as it lies when the step replays  */
    motion?: PlannedMotion
    /**  an arrival of anim.explain's send (the ring helper's effects, a
         pulse): the packet whose send it belongs to -- it goes with the
         packet's effects  */
    of?: AnimElement
    /**  a highlight's way back on an existing element (anim.explain): the
         engine writes the element's own fill colour as the slide gives it
         when the step replays (a theme colour with its modifiers);
         `color` is its resolved RRGGBB  */
    ownFill?: true
}

/**  a move of an explainer step, its path drawn by the engine from where
     the element's earlier moves of the document left it (`first`: from
     its place on the slide; `from`: from the end of the last motion path
     of the sequence appended to, an offset from its place in fractions of
     the slide): by an offset (inches), to a place (its top-left corner in
     inches, null: the axis stays), or along a connector (an existing one
     by key, or one planned in the document; `reverse`: from its end) --
     the first move of an element along a connector puts it on the
     connector's start, unless the sequence appended to moved it  */
export type PlannedMotion = { first: boolean, from?: { x: number, y: number } } & MotionPath

/**  the path of a move (see `PlannedMotion`); of a send (anim.explain
     `send`): along a connector from the element's place -- the path
     starts at the connector's start, the frame stays --; of an arrival
     ring (the ripple helper): from the helper's place to the centre of
     the element the connector's end is glued to (`target`), or to its
     end point (null: glued to nothing)  */
export type MotionPath =
    | { kind: "by", dx: number, dy: number }
    | { kind: "to", x: number | null, y: number | null }
    | { kind: "along", connector: AnimElement, label: string, reverse: boolean }
    | { kind: "send", connector: AnimElement, label: string, reverse: boolean }
    | { kind: "ripple", connector: AnimElement, label: string, reverse: boolean, target: AnimElement | null }

/**  the sequence an animation op works on: the main one, or the
     interactive one a click on an element starts  */
export type PlannedAnimSeq = { kind: "main" } | { kind: "trigger", el: AnimElement, id?: number, label: string }

/**  one animation change of a slide, in op order: effects appended to a
     sequence (anim.add, anim.set), or effects removed -- a sequence's
     (all sequences' when `seq` is null), an element's (all when `target`
     is null); with `nth` only the target's effects of the sequence at
     these positions among its effects in the slide's input (0-based, in
     sequence order: the rings of a packet an el.rm removes)  */
export type PlannedAnim =
    | { action: "add", seq: PlannedAnimSeq, steps: PlannedAnimStep[] }
    | { action: "clear", seq: PlannedAnimSeq | null, target: AnimElement | null, id?: number, nth?: number[] }

/**  an element whose text or chart data an op sets, with the paragraphs,
     series and categories the document leaves it: at the end of the
     slide pass its effects on parts beyond them go (`W_ANIM_DROPPED`) --
     an existing element with its shape id before the apply (absent on a
     new slide)  */
export interface PlannedTrim {
    target: AnimElement
    id?: number
    paragraphs?: number
    series?: number
    categories?: number
}

/**  the separator of the names in the key of a group's child: no shape
     name holds it (XML cannot store it)  */
const KEY_SEP = "\u0001"

/**
 *  The key of an existing element in the step list: a top-level shape's
 *  full name, a group child's path of full names (from the top-level
 *  group down) joined. Keys keep the names the slide had before the
 *  document: a renamed element keeps its key (`SlidePlanEntry.renamed`).
 *
 *  @param path - the full names from the top level down
 *  @returns the key
 */
export const elementKey = (path: readonly string[]): string => path.join(KEY_SEP)

/**
 *  The path of full names of an element key.
 *
 *  @param key - the key
 *  @returns the names from the top level down
 */
export const keyPath = (key: string): string[] => key.split(KEY_SEP)

/**
 *  Whether a key is an element's own or one of its descendants' (a group
 *  and what lies in it).
 *
 *  @param key - the key
 *  @param of - the element's key
 *  @returns true for the element and the elements in it
 */
export const keyWithin = (key: string, of: string): boolean => key === of || key.startsWith(`${of}${KEY_SEP}`)

export type { BandType }

/**  one review comment (or reply) comment.add puts on a slide  */
export interface PlannedComment {
    /**  the author's name and initials  */
    author: string
    initials: string
    /**  the text, a line per paragraph  */
    text: string
    /**  the index of the slide's comment it replies to, null for a new
         comment  */
    replyTo: number | null
}

/**  a group el.group forms: its name, the key its step list gives it
     (`\u0002group:<op>`, no element of the slide has it) and its
     members -- existing elements by key, elements planned before it  */
export interface PlannedGroup {
    name: string
    key: string
    members: (string | PlannedElement)[]
    /**  the input shape ids of the existing members (content guard)  */
    ids: number[]
}

/**  the format of an updating date or the text of a fixed one
     (slide.fill `date`)  */
export type DateSetting = { format: string } | { fixed: string }

/**  the band types in the order their layout copies enter a slide  */
export const BAND_TYPES: readonly BandType[] = [ "ftr", "sldNum", "dt" ]

/**  one change of the stacking order on a slide (the view of the
     slide's `add` and `zOrder` steps): an existing top-level shape (by
     its full name) or an element planned in the document  */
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

/**  one el.set on an existing element  */
export interface PlannedEdit {
    /**  the element's key (`elementKey`: the full shape name of a
         top-level element)  */
    name: string
    /**  the element's shape id before the apply (the content guard lets
         a connector's geometry change by it), absent on a new slide  */
    id?: number
    /**  what changes  */
    set: ElementPatch
    /**  a footer-band placeholder after a `band` step of its type: the
         step addresses what that step left -- the layout's copy (named
         as the layout names it), else the slide's own by `name`  */
    band?: BandType
}

/**
 *  One step of a slide's work, replayed by the planner's model and by the
 *  engine in the order of `SlidePlanEntry.steps`. The planner files a step
 *  where the op comes, with these exceptions (`fileStep`), each keeping
 *  the contract of the ops (README "Ops of one document that meet"):
 *
 *  -   `relayout` and `replace` read the slide as it came (a layout
 *      change re-bases the slide, text.replace sees what the slide
 *      carried): they file ahead of every other step, in op order;
 *  -   a `fill` rewrites its placeholder's content: it files ahead of the
 *      steps addressing the placeholder (el.set fields then format the
 *      text it leaves, an earlier el.set text gives way);
 *  -   a `band` step replaces the slide's placeholder of its type: it
 *      files ahead of the stacking steps and of the steps addressing that
 *      placeholder (they address what it leaves), a band set anew takes
 *      the place of the earlier one of its type;
 *  -   a `remove` files ahead of the stacking steps (they count the
 *      shapes that remain), the fills of its element along.
 *
 *  A step kind is added by a member here and a handler in the engine's
 *  replay table (`engine/inplace/slides.ts`).
 */
export type SlideStep =
    /**  a layout change of a kept slide (slide.fill `layout`)  */
    | { kind: "relayout", relayout: PlannedRelayout }
    /**  a text.replace on the content the slide carries before the apply  */
    | { kind: "replace", replace: PlannedReplace }
    /**  an existing top-level element removed (el.rm), by full name; a
         footer-band placeholder after a `band` step of its type as that
         step left it; `helper`: the arrival-ring helper of an explainer
         (it carries no content: the slide's other content stays as the
         guard checks it)  */
    | { kind: "remove", name: string, band?: BandType, helper?: true }
    /**  a placeholder fill (text or picture)  */
    | { kind: "fill", fill: PlannedFill }
    /**  an el.set on an existing element  */
    | { kind: "edit", edit: PlannedEdit }
    /**  the slide's own background (colour, picture, gradient) or none  */
    | { kind: "background", background: PlannedBackground }
    /**  a footer-band placeholder set anew: the footer text, `true` to
         show the layout's copy, `false` to remove it; a date's format or
         fixed text (`date`)  */
    | { kind: "band", band: BandType, content: string | boolean, date?: DateSetting }
    /**  the speaker notes  */
    | { kind: "notes", text: RichText }
    /**  an element el.add generates: it enters in front, then moves where
         its `zOrder` says  */
    | { kind: "add", element: PlannedElement, zOrder: ZOrder }
    /**  a stacking move (el.set `zOrder`) of an existing top-level shape
         (by full name) or an element planned in the document  */
    | { kind: "zOrder", target: string | PlannedElement, zOrder: ZOrder, band?: BandType }
    /**  a glued connector routed anew between its ends (an end moved): an
         existing one by key, with its name and shape id before the
         apply, or one planned in the document  */
    | { kind: "route", target: string | PlannedElement, name: string, id: number | null }
    /**  an animation change (anim.add, anim.set, anim.clear, anim.explain)  */
    | { kind: "anim", anim: PlannedAnim }
    /**  elements grouped (el.group)  */
    | { kind: "group", group: PlannedGroup }
    /**  an existing group ungrouped (el.ungroup), by key: its children
         (by key) take its place, the transform baked into them; the
         input shape ids of the connectors in it (their geometry
         changes), of the group and of what lies in it (content guard)  */
    | { kind: "ungroup", target: string, name: string, children: string[], connectors: number[], id: number, ids: number[] }

/**  a step of one kind  */
export type StepOf<K extends SlideStep["kind"]> = Extract<SlideStep, { kind: K }>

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

/**  the planned future of one output slide: its identity and state, and
     the work on its content as one step list (`steps`); the work by kind
     (`fills`, `edits`, `elements`, ...) are read-only views of the list  */
export class SlidePlanEntry {
    /**  op-ordered work on the slide's content (see `SlideStep`)  */
    steps: SlideStep[] = []
    /**  replacements text.replace ops made in the slide's planned content
         (fills, el.set texts, elements, footer, notes), per op  */
    replaced: { op: number, count: number }[] = []
    /**  the section the slide belongs to once the plan models sections
         (`MutationPlan.sections` not null), null otherwise  */
    section: PlannedSection | null = null
    /**  the read model of a kept slide after its layout changes
         (slide.fill `layout`), null when the slide keeps its layout  */
    relayout: RelayoutPlan | null = null
    /**  the names el.set `rename` gave existing elements, by key: later
         ops address them by the new name  */
    renamed = new Map<string, string>()
    /**  the transition an op sets (slide.add/slide.fill `transition`,
         slide.morph), null: the slide keeps its own  */
    transition: PlannedTransition | null = null
    /**  the review comments and replies comment.add puts on the slide,
         in op order  */
    comments: PlannedComment[] = []
    /**  the elements whose effects on parts they no longer have go at
         the end of the slide pass, set after the whole document  */
    trims: PlannedTrim[] = []

    /**
     *  Create a plan entry with an empty step list.
     *
     *  @param source - where the slide content comes from
     *  @param virtualId - virtual id during planning: real sldId for kept
     *                     slides, negative for new
     *  @param title - tracked title (for title: selectors within the same
     *                 ops document)
     *  @param layoutIndex - layout index the slide uses (-1 when unknown)
     *  @param hidden - whether the output slide is hidden ("Hide Slide",
     *                  `show="0"`): kept slides inherit the source slide's
     *                  state, new slides default visible
     */
    constructor (
        public source: { kind: "self", part: string } | { kind: "seed", layoutIndex: number },
        public virtualId: number,
        public title: string | null,
        public layoutIndex: number,
        public hidden = false
    ) {}

    /**  the steps of one kind, in list order  */
    stepsOf<K extends SlideStep["kind"]>(kind: K): StepOf<K>[] {
        return this.steps.filter((s): s is StepOf<K> => s.kind === kind)
    }

    /**  placeholder fills  */
    get fills(): PlannedFill[] {
        return this.stepsOf("fill").map((s) => s.fill)
    }

    /**  el.set changes of existing elements  */
    get edits(): PlannedEdit[] {
        return this.stepsOf("edit").map((s) => s.edit)
    }

    /**  elements to generate via PptxGenJS, in op order  */
    get elements(): PlannedElement[] {
        return this.stepsOf("add").map((s) => s.element)
    }

    /**  stacking-order changes (el.add placements, el.set zOrder)  */
    get zOrder(): PlannedZOrder[] {
        return this.steps.flatMap((s): PlannedZOrder[] => s.kind === "add" ? [ { target: s.element, zOrder: s.zOrder, add: true } ]
            : s.kind === "zOrder" ? [ { target: s.target, zOrder: s.zOrder, add: false } ] : [])
    }

    /**  existing elements to remove, by shape name  */
    get removeNames(): string[] {
        return this.stepsOf("remove").map((s) => s.name)
    }

    /**  whether an existing element is removed (or lies in a removed
         group), by key  */
    removed(key: string): boolean {
        return this.stepsOf("remove").some((s) => keyWithin(key, s.name))
    }

    /**  the names of the connectors routed anew, each once  */
    get rerouted(): string[] {
        return [ ...new Set(this.stepsOf("route").map((s) => s.name)) ]
    }

    /**  the animation changes, in op order  */
    get anims(): PlannedAnim[] {
        return this.stepsOf("anim").map((s) => s.anim)
    }

    /**  text.replace ops on the slide's existing content, in op order  */
    get replaces(): PlannedReplace[] {
        return this.stepsOf("replace").map((s) => s.replace)
    }

    /**  speaker notes to set, null = leave untouched  */
    get notes(): RichText | null {
        return this.stepsOf("notes").at(-1)?.text ?? null
    }

    /**  the slide's own background to set, null = leave untouched  */
    get background(): PlannedBackground | null {
        return this.stepsOf("background").at(-1)?.background ?? null
    }

    /**  footer text to set, null = leave untouched  */
    get footer(): string | null {
        return this.bandContent("ftr") as string | null
    }

    /**  show (true) or remove (false) the slide number, null = leave
         untouched  */
    get slideNumber(): boolean | null {
        return this.bandContent("sldNum") as boolean | null
    }

    /**  show (true) or remove (false) the date, null = leave untouched  */
    get date(): boolean | null {
        return this.bandContent("dt") as boolean | null
    }

    /**  the content the last `band` step of a type sets, null when none  */
    bandContent(band: BandType): string | boolean | null {
        return this.stepsOf("band").findLast((s) => s.band === band)?.content ?? null
    }

    /**  whether the slide's content changes (a text.replace alone may
         find nothing: the engine checks)  */
    get changes(): boolean {
        return this.transition !== null || this.comments.length > 0 || this.steps.some((s) => s.kind !== "replace")
    }

    /**
     *  A copy of the entry for another output slide (slide.copy): the
     *  steps and the read model deep-copied together, so a later op on
     *  the copy never reaches the original's planned elements, and the
     *  copy's stacking steps keep their own elements.
     *
     *  @param virtualId - the copy's virtual id
     *  @returns the copy
     */
    copy(virtualId: number): SlidePlanEntry {
        const copy = new SlidePlanEntry(this.source, virtualId, this.title, this.layoutIndex, this.hidden)
        for (const element of this.elements)
            element.uid ??= randomUUID()
        const work = structuredClone({ steps: this.steps, relayout: this.relayout, replaced: this.replaced, renamed: this.renamed,
            transition: this.transition, comments: this.comments })
        copy.steps = work.steps
        copy.relayout = work.relayout
        copy.replaced = work.replaced
        copy.renamed = work.renamed
        copy.transition = work.transition
        copy.comments = work.comments
        copy.section = this.section
        return copy
    }
}

/**
 *  Create a fresh plan entry with an empty step list.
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
): SlidePlanEntry => new SlidePlanEntry(source, virtualId, title, layoutIndex, hidden)

/**  the stacking steps: they replay after the shapes they count are in
     place  */
const isStacking = (step: SlideStep): boolean => step.kind === "add" || step.kind === "zOrder"

/**  the shape name a step addresses, null for none (or a planned element)  */
export const stepTarget = (step: SlideStep): string | null => {
    switch (step.kind) {
        case "remove": return step.name
        case "fill": return step.fill.phName
        case "edit": return step.edit.name
        case "zOrder":
        case "route": return typeof step.target === "string" ? step.target : null
        default: return null
    }
}

/**  the index of the first step a predicate accepts, the list's length
     when none  */
const firstIndex = (steps: SlideStep[], pick: (step: SlideStep) => boolean): number => {
    const at = steps.findIndex(pick)
    return at < 0 ? steps.length : at
}

/**
 *  File a step into a slide's step list where its replay keeps the ops'
 *  contract (see `SlideStep`); a `band` step is filed by `fileBand`.
 *
 *  @param entry - the plan entry
 *  @param step - the step
 */
export const fileStep = (entry: SlidePlanEntry, step: Exclude<SlideStep, StepOf<"band">>): void => {
    const steps = entry.steps
    switch (step.kind) {
        case "relayout":
            steps.splice(firstIndex(steps, (s) => s.kind !== "relayout"), 0, step)
            break
        case "replace":
            steps.splice(firstIndex(steps, (s) => s.kind !== "relayout" && s.kind !== "replace"), 0, step)
            break
        case "fill": {
            const name = step.fill.phName
            steps.splice(firstIndex(steps, (s) => (s.kind === "edit" || s.kind === "remove") && stepTarget(s) === name), 0, step)
            break
        }
        case "remove": {
            /*  ahead of the stacking steps, the fills of its element along  */
            const at = firstIndex(steps, isStacking)
            const along = steps.slice(at).filter((s) => s.kind === "fill" && s.fill.phName === step.name)
            entry.steps = [ ...steps.slice(0, at).filter((s) => !along.includes(s)), ...along, step,
                ...steps.slice(at).filter((s) => !along.includes(s)) ]
            break
        }
        case "notes":
        case "background":
            /*  the last one counts  */
            entry.steps = [ ...steps.filter((s) => s.kind !== step.kind), step ]
            break
        default:
            steps.push(step)
    }
}

/**
 *  File a footer-band step: it takes the place of an earlier one of its
 *  type (unless a removal of the placeholder lies between), else it goes
 *  ahead of the stacking steps and of the given steps addressing the
 *  placeholder.
 *
 *  @param entry - the plan entry
 *  @param step - the band step
 *  @param addressing - the steps addressing the slide's placeholder of
 *                      that type (el.set edits and stacking moves)
 *  @param removes - whether a step removes the slide's placeholder of
 *                   that type
 */
export const fileBand = (entry: SlidePlanEntry, step: StepOf<"band">, addressing: (step: SlideStep) => boolean,
    removes: (step: SlideStep) => boolean): void => {
    const steps = entry.steps
    const earlier = steps.findLastIndex((s) => s.kind === "band" && s.band === step.band)
    if (earlier >= 0 && !steps.slice(earlier).some(removes)) {
        steps[earlier] = step
        return
    }
    steps.splice(Math.min(firstIndex(steps, isStacking), firstIndex(steps, addressing)), 0, step)
}

/**
 *  Drop the steps a predicate accepts.
 *
 *  @param entry - the plan entry
 *  @param drop - whether a step goes
 */
export const dropSteps = (entry: SlidePlanEntry, drop: (step: SlideStep) => boolean): void => {
    entry.steps = entry.steps.filter((s) => !drop(s))
}

/**
 *  Drop every el.set edit, stacking move and route planned so far for an
 *  existing element and the elements in it (it is removed: el.rm, a
 *  footer-band placeholder turned off, a layout change).
 *
 *  @param entry - the plan entry
 *  @param name - the element's key (the full shape name of a top-level
 *                element)
 */
export const dropEdits = (entry: SlidePlanEntry, name: string): void => {
    dropSteps(entry, (s) => (s.kind === "edit" || s.kind === "zOrder" || s.kind === "route")
        && keyWithin(stepTarget(s) ?? "", name) && stepTarget(s) !== null)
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
    dropSteps(entry, (s) => s.kind === "edit" && !Object.values(s.edit.set).some((v) => v !== undefined))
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
    /**  the pairing of every slide the document gives a Morph
         transition, after the whole document  */
    morphs: MorphReport[]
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
