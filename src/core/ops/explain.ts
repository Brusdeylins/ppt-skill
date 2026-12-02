/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/explain: the plan transformer of anim.explain -- an explainer
**  animation in plain terms, expanded deterministically into the effects
**  anim.set writes. One step is one click group (or, with `wait`, an
**  automatic advance): its first effect starts it, the others play with
**  it. `show` is an entrance (default fade, 0.5 s), `hide` an exit (the
**  same), `highlight` a fill colour held until the next step resets it
**  (changeFillColor there and back) or a pulse (flashBulb), `move` a
**  motion path by an offset, to a place, or along a connector -- its path
**  drawn by the engine from the slide as it lies then (appended steps
**  move an element from where the sequence's last motion path left it; a
**  path that is no polyline fails). An element's first
**  show or hide decides whether it starts hidden, as PowerPoint decides
**  it (appended steps start from what the sequence leaves visible); a
**  show of a visible element, a hide of a hidden one, a highlight or
**  move of a hidden one fail. What the steps say becomes paragraphs of
**  the speaker notes, `[n] ...` for step n (`[Trigger n] ...` for the
**  sequence a click on `Trigger` starts), in place of the ones a former
**  anim.explain of the sequence wrote; the other paragraphs stay.
*/

import { PptcError } from "../../infra/errors.js"
import type { AnimExplainOp } from "../../schema/ops.js"
import type { AnimStep, AnimType, ElementAddress, ExplainDefaults, ExplainHighlight, ExplainMove, ExplainStep,
    ExplainTarget, Paragraph, RichText } from "../../schema/payloads.js"
import { effectParams, findEffect } from "../anim/effects.js"
import type { Frame } from "../model.js"
import { replaceRichText } from "../text-replace.js"
import type { LintWarning } from "../lint.js"
import { fileStep, slideAddrOf, type AnimElement, type PlanContext, type OpHandler, type MotionPath, type PlannedAnimSeq,
    type PlannedAnimStep, type PlannedMotion, type SlidePlanEntry } from "./registry.js"
import { resolveEntry } from "./fill-common.js"
import { addressText, allElements, editableShapes, nameMatches } from "./address.js"
import { fileAdd, frameOf, planStep, resolveAnim, sequenceEffects, sequenceOf, type AnimResolved, type MoveEnd } from "./anim.js"
import { coveredText } from "./elements.js"

/**  the defaults of the actions: show and hide fade in 0.5 s, a
     highlight colours in accent2 within 0.5 s, a move takes 1 s  */
const SHOW = { effect: "fade", duration: 0.5 }
const HIDE = { effect: "fade", duration: 0.5 }
const HIGHLIGHT = { color: "accent2", duration: 0.5 }
const MOVE = { duration: 1 }

/**  the effect of a motion path: its own path drawn per move  */
const MOTION = "lineRight"

/**  one effect of an expanded step, before it is planned  */
interface Expanded {
    /**  the action it comes from, for the checks and messages  */
    action: "show" | "hide" | "highlight" | "move" | "reset"
    step: AnimStep
    motion?: MotionPath
    /**  a reset of an existing element: to its own fill as the slide
         gives it  */
    ownFill?: true
}

/**  one show or hide of a step after planning: its element, the
     paragraphs (null: the whole element)  */
interface Visibility {
    action: "show" | "hide"
    el: AnimElement
    label: string
    paras: number[] | null
}

/**  the actions' effect of show or hide as the defaults give it, checked
     against the catalogue  */
const visibilityEffect = (type: AnimType, given: ExplainDefaults["show"], fallback: { effect: string, duration: number },
    name: string): { effect: string, dir?: string, duration?: number } => {
    const effect = given?.effect ?? fallback.effect
    const ref = findEffect(type, effect, given?.dir)
    if (typeof ref === "string")
        throw new PptcError("E_SCHEMA", `defaults.${name}: ${ref}`)
    const timed = effectParams(ref).duration
    if (given?.duration !== undefined && !timed)
        throw new PptcError("E_SCHEMA", `defaults.${name}: ${type} effect '${effect}' has no duration of its own`)
    const duration = given?.duration ?? (given?.effect === undefined ? fallback.duration : undefined)
    return { effect, ...given?.dir !== undefined && { dir: given.dir }, ...timed && duration !== undefined && { duration } }
}

/**  the address of a show or hide target  */
const targetOf = (target: ExplainTarget): AnimStep["target"] =>
    typeof target === "string" || Array.isArray(target) ? target : { el: target.el, paragraph: target.paragraph }

/**  a single action or a list as a list  */
const listOf = <T>(value: T | T[] | undefined): T[] => value === undefined ? [] : Array.isArray(value) ? value : [ value ]

/**  the solid fill a highlight returns an element to: its own as the
     document leaves it so far, null when it has none  */
const fillOf = (entry: SlidePlanEntry, target: AnimResolved): string | null => {
    if (typeof target.el !== "string") {
        const spec = target.el.spec
        return spec.type === "shape" || spec.type === "textbox" ? spec.fill ?? null : null
    }
    const key = target.el
    return entry.edits.findLast((e) => e.name === key && e.set.fill !== undefined)?.set.fill ?? target.found?.shape.fill ?? null
}

/**  whether two resolved elements are the same  */
const same = (a: AnimElement, b: AnimElement): boolean => a === b

/**
 *  Expand the steps into the effects of a sequence (anim.set steps) and
 *  plan them: the targets resolved, the effects checked.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param op - the op
 *  @returns the planned effects in order
 *  @throws PptcError E_SCHEMA for an invalid step or default,
 *          E_ADDR_NOTFOUND / E_ADDR_AMBIGUOUS for an address
 */
const expand = (ctx: PlanContext, entry: SlidePlanEntry, op: AnimExplainOp, seq: PlannedAnimSeq): PlannedAnimStep[] => {
    const defaults = op.defaults ?? {}
    const show = visibilityEffect("entrance", defaults.show, SHOW, "show")
    const hide = visibilityEffect("exit", defaults.hide, HIDE, "hide")
    const color = defaults.highlight?.color ?? HIGHLIGHT.color
    const colorDuration = defaults.highlight?.duration ?? HIGHLIGHT.duration
    const moveDuration = defaults.move?.duration ?? MOVE.duration

    const planned: PlannedAnimStep[] = []
    const shows: Visibility[][] = []
    /*  appended: the moves start where the sequence leaves the elements  */
    const moved = op.mode === "append" ? priorMoves(ctx, entry, seq) : new Map<AnimElement, MoveEnd>()
    const movers: { step: number, el: AnimElement, label: string }[] = []
    const actors: { step: number, el: AnimElement, label: string, what: string }[] = []
    /*  the colour highlights of the previous step, reset by this one  */
    let held: { address: ElementAddress, el: AnimResolved, fill: string }[] = []

    op.steps.forEach((step: ExplainStep, i) => {
        const where = `steps[${i}]`
        try {
            const effects: Expanded[] = []
            for (const target of step.show ?? [])
                effects.push({ action: "show", step: { target: targetOf(target), type: "entrance", ...show } })
            for (const target of step.hide ?? [])
                effects.push({ action: "hide", step: { target: targetOf(target), type: "exit", ...hide } })
            const highlighted: { address: ElementAddress, el: AnimResolved, fill: string }[] = []
            for (const h of listOf<ExplainHighlight>(step.highlight)) {
                const el = resolveAnim(ctx, entry, h.el)
                actors.push({ step: i, el: el.el, label: el.label, what: "highlight" })
                if (h.style === "pulse") {
                    effects.push({ action: "highlight", step: { target: h.el, type: "emphasis", effect: "flashBulb",
                        ...defaults.highlight?.duration !== undefined && { duration: defaults.highlight.duration } } })
                    continue
                }
                const fill = fillOf(entry, el)
                if (fill === null)
                    throw new PptcError("E_SCHEMA", `highlight '${el.label}' (style 'color') needs an element with a solid fill of its own `
                        + "to return to -- give it a fill (el.add / el.set 'fill'), or highlight it with style 'pulse'")
                highlighted.push({ address: h.el, el, fill })
                effects.push({ action: "highlight", step: { target: h.el, type: "emphasis", effect: "changeFillColor", color: h.color ?? color,
                    duration: colorDuration } })
            }
            for (const m of listOf<ExplainMove>(step.move))
                effects.push(planMove(ctx, entry, m, moveDuration, movers, i, moved))
            /*  the colours of the previous step go back (an element this
                step colours again takes its new colour instead)  */
            for (const h of held)
                if (!highlighted.some((n) => same(n.el.el, h.el.el)))
                    effects.push({ action: "reset", step: { target: h.address, type: "emphasis", effect: "changeFillColor", color: h.fill,
                        duration: colorDuration }, ...typeof h.el.el === "string" && { ownFill: true as const } })
            held = highlighted

            /*  one click group (or one automatic advance), the effects
                in parallel  */
            const visible: Visibility[] = []
            effects.forEach((fx, n) => {
                const one: AnimStep = { ...fx.step, start: n > 0 ? "with" : step.wait === undefined ? "click" : "after",
                    ...step.wait !== undefined && step.wait > 0 && { delay: step.wait } }
                const done = planStep(ctx, entry, one, null)
                if (fx.motion !== undefined)
                    done.motion = { ...fx.motion, first: false }
                if (fx.ownFill === true)
                    done.ownFill = true
                planned.push(done)
                if (fx.action === "show" || fx.action === "hide") {
                    const part = done.part
                    const paras = part === null || !("paragraph" in part) ? null : typeof part.paragraph === "number" ? [ part.paragraph ]
                        : Array.isArray(part.paragraph) ? range(part.paragraph[0], part.paragraph[1]) : null
                    visible.push({ action: fx.action, el: done.target, label: done.label, paras })
                }
            })
            shows.push(visible)
        }
        catch (err) {
            if (err instanceof PptcError)
                throw new PptcError(err.code, `${where}: ${err.message}`, err.details)
            throw err
        }
    })
    /*  appended: the steps start from what the sequence leaves visible  */
    const prior = op.mode === "append" ? priorVisibility(ctx, entry, seq) : { whole: new Map(), paras: new Map() }
    checkVisibility(shows, [ ...movers.map((m) => ({ ...m, what: "move" })), ...actors ], prior)

    /*  the first move of an element starts from its place -- or, when
        the sequence appended to moved it, from where its last motion
        path left it (the engine continues an earlier anim.explain's
        moves of the document by itself)  */
    const seen = new Set<AnimElement>()
    for (const step of planned)
        if (step.motion !== undefined && !seen.has(step.target)) {
            seen.add(step.target)
            const end = moved.get(step.target)
            if (end === undefined)
                step.motion.first = true
            else if (typeof end === "object" && !("unknown" in end))
                step.motion.from = end
        }
    return planned
}

/**
 *  Where the sequence the steps append to leaves the elements it moves,
 *  as the document leaves it so far (its effects as read, cleared and
 *  planned): by the last motion path of each whole element.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param seq - the sequence
 *  @returns the end of each moved element's last motion path
 */
const priorMoves = (ctx: PlanContext, entry: SlidePlanEntry, seq: PlannedAnimSeq): Map<AnimElement, MoveEnd> => {
    const found = new Map(allElements(entry, editableShapes(ctx, entry)).map((f) => [ f.key, f ]))
    const key = seq.kind === "main" ? "main" : seq.el
    const moved = new Map<AnimElement, MoveEnd>()
    for (const e of sequenceEffects(ctx, entry, found))
        if (e.seq === key && e.part === null && e.move !== undefined)
            moved.set(e.el, e.move)
    return moved
}

/**  the paragraphs of a range  */
const range = (first: number, last: number): number[] => Array.from({ length: last - first + 1 }, (_, k) => first + k)

/**
 *  Plan one move: its element resolved, its effect a motion path with
 *  the path left to the engine; along a connector, the connector checked
 *  (a straight or elbow one) and the element (a top-level one with a
 *  frame of its own when the move puts it on the connector's start).
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param move - the move as given
 *  @param duration - its duration in seconds
 *  @param movers - the moves so far (appended to)
 *  @param step - the step's position
 *  @param moved - where the sequence appended to leaves the elements it
 *                 moved
 *  @returns the expanded effect
 *  @throws PptcError E_SCHEMA when the sequence appended to moved the
 *          element on a path pptc cannot follow
 */
const planMove = (ctx: PlanContext, entry: SlidePlanEntry, move: ExplainMove, duration: number,
    movers: { step: number, el: AnimElement, label: string }[], step: number, moved: Map<AnimElement, MoveEnd>): Expanded => {
    const mover = resolveAnim(ctx, entry, move.el)
    const kind = typeof mover.el === "string" ? mover.found?.shape.type : mover.el.spec.type
    if (kind === "connector")
        throw new PptcError("E_SCHEMA", `'${mover.label}' is a connector: an explainer moves shapes, textboxes and pictures`)
    const before = moved.get(mover.el)
    if (typeof before === "object" && "unknown" in before)
        throw new PptcError("E_SCHEMA", `'${mover.label}' was moved before in the sequence appended to, on ${before.unknown} -- pptc `
            + "cannot tell where that leaves it, so an appended move would start from the wrong place: explain the sequence anew "
            + "(mode 'replace'), or append no move of it")
    /*  the engine draws the path from the element's own frame  */
    const found = mover.found
    if (found !== null && found.shape.frame === null && !entry.edits.some((e) => e.name === found.key && e.set.frame !== undefined))
        throw new PptcError("E_SCHEMA", `'${mover.label}' takes its frame from the layout: give it one of its own (el.set frame) before `
            + "it moves")
    const first = !movers.some((m) => same(m.el, mover.el)) && before === undefined
    movers.push({ step, el: mover.el, label: mover.label })
    const effect: Expanded = { action: "move", step: { target: move.el, type: "path", effect: MOTION, duration } }
    if ("to" in move) {
        const to = move.to
        effect.motion = "dx" in to || "dy" in to ? { kind: "by", dx: "dx" in to ? to.dx ?? 0 : 0, dy: "dy" in to ? to.dy ?? 0 : 0 }
            : { kind: "to", x: "x" in to ? to.x ?? null : null, y: "y" in to ? to.y ?? null : null }
        return effect
    }
    const connector = resolveAnim(ctx, entry, move.along)
    if (typeof connector.el === "string" ? connector.found?.shape.type !== "connector" : connector.el.spec.type !== "connector")
        throw new PptcError("E_SCHEMA", `'${connector.label}' is no connector: 'along' follows a straight or elbow connector`)
    const route = typeof connector.el === "string" ? connector.found?.shape.route
        : connector.el.spec.type === "connector" ? connector.el.spec.route ?? "straight" : undefined
    if (route === "curved")
        throw new PptcError("E_SCHEMA", `connector '${connector.label}' is curved: 'along' follows a straight or elbow connector`)
    if (first && found !== null && (found.parent !== null || found.shape.type === "placeholder"))
        throw new PptcError("E_SCHEMA", `'${mover.label}' moves along '${connector.label}' first, which puts it on the connector's `
            + "start: a top-level shape, textbox or picture (no placeholder, no group's child) moves so")
    effect.motion = { kind: "along", connector: connector.el, label: connector.label, reverse: move.reverse ?? false }
    return effect
}

/**  what is visible as a sequence leaves it: elements and paragraphs
     by whether its last show or hide of them is a show  */
interface Shown {
    whole: Map<AnimElement, boolean>
    paras: Map<AnimElement, Map<number, boolean>>
}

/**
 *  What a sequence leaves visible as the document leaves it so far (its
 *  effects as read, cleared and planned): the elements and paragraphs it
 *  shows or hides, by its last entrance or exit of them. The paragraphs
 *  a planned `each` builds are left out (they are known when the text is
 *  written).
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param seq - the sequence
 *  @returns the visible state
 */
const priorVisibility = (ctx: PlanContext, entry: SlidePlanEntry, seq: PlannedAnimSeq): Shown => {
    const found = new Map(allElements(entry, editableShapes(ctx, entry)).map((f) => [ f.key, f ]))
    const key = seq.kind === "main" ? "main" : seq.el
    const shown: Shown = { whole: new Map(), paras: new Map() }
    for (const e of sequenceEffects(ctx, entry, found).filter((x) => x.seq === key && (x.type === "entrance" || x.type === "exit")))
        if (e.part === null)
            shown.whole.set(e.el, e.type === "entrance")
        else if ("paragraph" in e.part && e.part.paragraph !== "each") {
            const map = shown.paras.get(e.el) ?? new Map<number, boolean>()
            shown.paras.set(e.el, map)
            map.set(e.part.paragraph, e.type === "entrance")
        }
    return shown
}

/**
 *  Check the shows and hides of the steps against what is visible: an
 *  element (or paragraph) starts hidden when its first show or hide is a
 *  show (as PowerPoint plays it), a show needs it hidden, a hide visible;
 *  an element is shown either as a whole or by paragraph; a highlight or
 *  a move needs its element visible during its step.
 *
 *  @param steps - the shows and hides per step
 *  @param actors - the highlights and moves with their steps
 *  @param prior - what the sequence the steps append to leaves visible
 *                 (elements and paragraphs it shows or hides)
 *  @throws PptcError E_SCHEMA naming the step and the element
 */
const checkVisibility = (steps: Visibility[][], actors: { step: number, el: AnimElement, label: string, what: string }[],
    prior: Shown): void => {
    const all = steps.flat()
    const fail = (i: number, message: string): never => {
        throw new PptcError("E_SCHEMA", `steps[${i}]: ${message}`)
    }
    /*  the visible state of every element and paragraph: as the sequence
        appended to leaves it, else from its first show or hide  */
    const whole = new Map<AnimElement, boolean>(prior.whole)
    const paras = new Map<AnimElement, Map<number, boolean>>([ ...prior.paras ].map(([ el, map ]) => [ el, new Map(map) ]))
    const byParagraph = new Set(all.filter((v) => v.paras !== null).map((v) => v.el))
    for (const v of all) {
        if (v.paras === null) {
            if (!whole.has(v.el))
                whole.set(v.el, v.action !== "show")
            continue
        }
        const map = paras.get(v.el) ?? new Map<number, boolean>()
        paras.set(v.el, map)
        for (const p of v.paras)
            if (!map.has(p))
                map.set(p, v.action !== "show")
    }
    for (const v of all)
        if (v.paras === null && v.action === "show" && byParagraph.has(v.el))
            fail(steps.findIndex((s) => s.includes(v)), `'${v.label}' is shown as a whole and by paragraph -- show it one way`)

    steps.forEach((step, i) => {
        const shownNow = new Set<AnimElement>()
        const touched = new Map<AnimElement, Set<string>>()
        const before = new Map(whole)
        for (const v of step) {
            const units = touched.get(v.el) ?? new Set<string>()
            touched.set(v.el, units)
            for (const k of v.paras === null ? [ "*" ] : v.paras.map(String)) {
                if (units.has(k))
                    fail(i, `'${v.label}'${k === "*" ? "" : ` paragraph ${k}`} is shown or hidden twice in one step`)
                units.add(k)
            }
            if (v.paras === null) {
                const isVisible = whole.get(v.el) ?? true
                if (v.action === "show" && isVisible)
                    fail(i, `'${v.label}' is visible at this step -- hide it first, or show it only here (it then starts hidden)`)
                if (v.action === "hide" && !isVisible)
                    fail(i, `'${v.label}' is hidden at this step -- show it first`)
                whole.set(v.el, v.action === "show")
                if (v.action === "show")
                    shownNow.add(v.el)
                continue
            }
            if (!(before.get(v.el) ?? true))
                fail(i, `'${v.label}' is hidden at this step -- show it before its paragraphs`)
            const map = paras.get(v.el) as Map<number, boolean>
            for (const p of v.paras) {
                const isVisible = map.get(p) ?? true
                if (v.action === "show" && isVisible)
                    fail(i, `paragraph ${p} of '${v.label}' is visible at this step -- hide it first, or show it only here`)
                if (v.action === "hide" && !isVisible)
                    fail(i, `paragraph ${p} of '${v.label}' is hidden at this step -- show it first`)
                map.set(p, v.action === "show")
            }
        }
        for (const a of actors.filter((x) => x.step === i))
            if (!(before.get(a.el) ?? true) && !shownNow.has(a.el))
                fail(i, `'${a.label}' is hidden at this step -- show it before (or in) the step that ${a.what === "move" ? "moves" : "highlights"} it`)
    })
}

/**  the paragraphs of speaker notes  */
const paragraphs = (text: string): string[] => text === "" ? [] : text.split("\n")

/**  the plain text of a paragraph of rich notes  */
const paragraphText = (p: Paragraph): string =>
    p.runs?.map((r) => r.text).join("") ?? p.text ?? ""

/**
 *  The speaker notes of a slide as the document leaves them so far: the
 *  notes an op set, else the slide's existing ones (rich text when they
 *  are) with an earlier text.replace of them applied.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @returns the notes and the replacements an earlier text.replace made
 *           in them
 */
const notesBase = (ctx: PlanContext, entry: SlidePlanEntry): { base: RichText, replaced: { op: number, count: number }[] } => {
    const replaced: { op: number, count: number }[] = []
    let base: RichText = entry.notes ?? ""
    if (entry.notes === null) {
        const part = entry.source.kind === "self" ? entry.source.part : null
        const slide = part === null ? undefined : ctx.deck.slides.find((s) => s.part === part)
        base = slide?.notesParagraphs?.map((p): Paragraph => ({ ...p })) ?? slide?.notes ?? ""
        for (const { replace } of entry.stepsOf("replace"))
            if (replace.notes) {
                const done = replaceRichText(base, replace)
                base = done.text
                if (done.count > 0)
                    replaced.push({ op: replace.op, count: done.count })
            }
    }
    return { base, replaced }
}

/**
 *  Set the speaker notes of a slide: the notes set here take in what an
 *  earlier text.replace found in the slide's existing notes.
 *
 *  @param entry - the plan entry
 *  @param notes - the new notes and the replacements made in them
 */
const setNotes = (entry: SlidePlanEntry, notes: { text: RichText, replaced: { op: number, count: number }[] }): void => {
    for (const { replace } of entry.stepsOf("replace"))
        replace.notes = false
    entry.replaced.push(...notes.replaced)
    fileStep(entry, { kind: "notes", text: notes.text })
}

/**
 *  The speaker notes with what the steps say: the paragraphs of the
 *  sequence (`[n] ...`, `[Trigger n] ...`) a former anim.explain wrote
 *  give way to the new ones (`replace`) or are continued (`append`); the
 *  other paragraphs stay -- with their formatting, when the notes are
 *  rich text. The notes as the document leaves them so far are the base
 *  -- an earlier text.replace of the slide's notes applied.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param op - the op
 *  @returns the new notes and the replacements an earlier text.replace
 *           made in them, null when the notes stay as they are
 */
const explainNotes = (ctx: PlanContext, entry: SlidePlanEntry, op: AnimExplainOp):
    { text: RichText, replaced: { op: number, count: number }[] } | null => {
    const says = op.steps.map((s) => s.say)
    const { base, replaced } = notesBase(ctx, entry)
    const label = op.on === undefined || op.on === "main" ? "" : `${addressText(op.on.click)} `
    const escaped = label.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")
    const mark = new RegExp(`^\\[${escaped}(\\d+)\\] `)
    /*  plain notes stay plain: a paragraph per line  */
    const rich = typeof base === "string" ? null : base
    const lines = typeof base === "string" ? paragraphs(base) : base.map(paragraphText)
    const mine = lines.flatMap((line, k) => mark.test(line) ? [ k ] : [])
    if (says.every((s) => s === undefined) && (op.mode === "append" || mine.length === 0))
        return null
    const offset = op.mode === "append" ? Math.max(0, ...mine.map((k) => Number(mark.exec(lines[k] as string)?.[1] ?? "0"))) : 0
    const block = says.flatMap((say, i) => say === undefined ? [] : [ `[${label}${offset + i + 1}] ${say}` ])
    const items: (string | Paragraph)[] = rich ?? lines
    const blockItems: (string | Paragraph)[] = rich === null ? block : block.map((text) => ({ text }))
    let out: (string | Paragraph)[]
    if (op.mode === "append") {
        const after = mine.length === 0 ? items.length : (mine.at(-1) as number) + 1
        out = [ ...items.slice(0, after), ...blockItems, ...items.slice(after) ]
    }
    else {
        const first = mine[0] ?? items.length
        const kept = items.filter((_, k) => !mine.includes(k))
        const insert = first - mine.filter((k) => k < first).length
        out = [ ...kept.slice(0, insert), ...blockItems, ...kept.slice(insert) ]
    }
    if (rich === null)
        return { text: (out as string[]).join("\n"), replaced }
    return { text: out.length === 0 ? "" : out as Paragraph[], replaced }
}

/**
 *  Drop what anim.explain wrote into the speaker notes of a slide whose
 *  timeline goes (the copy slide.morph makes): the paragraphs of every
 *  sequence -- `[n] ...` of the main one, `[Trigger n] ...` of the one a
 *  click on a trigger starts (the trigger named as an address names it).
 *  The other paragraphs stay, with their formatting when the notes are
 *  rich text; the notes as the document leaves them so far are the base.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param triggers - the paths of full names of the slide's triggers
 */
export const dropExplainNotes = (ctx: PlanContext, entry: SlidePlanEntry, triggers: string[][]): void => {
    const { base, replaced } = notesBase(ctx, entry)
    const lines = typeof base === "string" ? paragraphs(base) : base.map(paragraphText)
    const explained = (line: string): boolean => {
        const mark = /^\[(?:([^\]]+) )?\d+\] /.exec(line)
        const path = mark?.[1]?.split(" / ")
        return mark !== null && (path === undefined || triggers.some((t) => t.length === path.length
            && t.every((name, i) => nameMatches(name, path[i] as string))))
    }
    if (!lines.some(explained))
        return
    const kept = (typeof base === "string" ? lines : base as (string | Paragraph)[]).filter((_, k) => !explained(lines[k] as string))
    setNotes(entry, { text: typeof base === "string" ? (kept as string[]).join("\n") : kept.length === 0 ? "" : kept as Paragraph[], replaced })
}

/**
 *  W_ANIM_STATIC of a move: an element whose moves (by offsets and to
 *  places, from a frame the plan knows -- appended, from where the
 *  sequence's last motion path left it) end over text -- the end picture
 *  of the slide show hides that text; not one a later step hides (its
 *  last effect an exit: it leaves the end picture). Moves along a
 *  connector end where the engine routes it: the engine checks them when
 *  the apply runs.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param planned - the planned effects
 *  @returns the warnings
 */
const lintMoves = (ctx: PlanContext, entry: SlidePlanEntry, planned: PlannedAnimStep[]): LintWarning[] => {
    const warnings: LintWarning[] = []
    const moved = [ ...new Set(planned.filter((s) => s.motion !== undefined).map((s) => s.target)) ]
    for (const el of moved) {
        if (planned.findLast((s) => s.target === el && s.part === null)?.type === "exit")
            continue
        const moves = planned.filter((s) => s.target === el && s.motion !== undefined)
        let frame: Frame | null = frameOf(ctx, entry, { target: el })
        /*  appended: from where the sequence left it (an earlier
            anim.explain of the document: where the engine draws it)  */
        const start = (moves[0] as PlannedAnimStep).motion as PlannedMotion
        if (frame !== null && !start.first) {
            const size = ctx.deck.slideSize
            frame = start.from === undefined ? null : { ...frame, x: frame.x + start.from.x * size.w, y: frame.y + start.from.y * size.h }
        }
        for (const m of moves) {
            const motion = m.motion as PlannedMotion
            if (frame === null || motion.kind === "along") {
                frame = null
                break
            }
            frame = motion.kind === "by" ? { ...frame, x: frame.x + motion.dx, y: frame.y + motion.dy }
                : { ...frame, x: motion.x ?? frame.x, y: motion.y ?? frame.y }
        }
        const covered = frame === null ? [] : coveredText(ctx, entry, el, frame)
        const label = (moves[0] as PlannedAnimStep).label
        if (covered.length > 0)
            warnings.push({ code: "W_ANIM_STATIC", slide: slideAddrOf(ctx, entry), element: label, covers: covered[0] as string,
                message: `'${label}' ends its moves over the text of '${covered.join("', '")}': the end picture of the slide show hides `
                    + "it -- let the move end beside the text" })
    }
    return warnings
}

/**  op handler: anim.explain -- an explainer animation in steps,
     expanded into the effects of a sequence and the speaker notes  */
export const animExplain: OpHandler<AnimExplainOp> = {
    name: "anim.explain",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const seq = sequenceOf(ctx, entry, op.on)
        const planned = expand(ctx, entry, op, seq)
        const notes = explainNotes(ctx, entry, op)
        if (op.mode === "replace")
            fileStep(entry, { kind: "anim", anim: { action: "clear", seq, target: null } })
        fileAdd(ctx, entry, seq, planned)
        ctx.plan.warnings.push(...lintMoves(ctx, entry, planned))
        if (notes !== null)
            setNotes(entry, notes)
    }
}
