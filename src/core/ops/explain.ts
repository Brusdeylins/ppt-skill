/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/explain: the plan transformer of anim.explain -- an explainer
**  animation in plain terms, expanded deterministically into the effects
**  anim.set writes. One step is one click group (or, with `wait`, an
**  automatic advance): its first effect starts it, the others play with
**  it. `show` is an entrance (default fade, 0.5 s; an item may take an
**  effect of its own), `hide` an exit (the same), `highlight` a fill
**  colour held until the next step resets it (changeFillColor there and
**  back) or a pulse (flashBulb), `dim` a transparency held until an
**  `undim` (transparency 0), `move` a motion path by an offset, to a
**  place, or along a connector -- its path drawn by the engine from the
**  slide as it lies then (appended steps move an element from where the
**  sequence's last motion path left it; a path that is none pptc can
**  follow fails). Motion paths ease in and out (`ease`, PowerPoint's
**  smooth start and end) unless `linear`. `send` carries a packet along
**  a connector: it enters at the connector's start, travels, leaves at
**  its end, where the arrival plays -- a ring (`ripple`: the sequence's
**  ring helper, an element pptc adds off the slide, jumps there, grows
**  and fades), a pulse of the element the end is glued to, or nothing;
**  the step's highlights play on arrival. An element that is sent is
**  only ever sent. An element's first show or hide decides whether it
**  starts hidden, as PowerPoint decides it (appended steps start from
**  what the sequence leaves visible); a show of a visible element, a
**  hide of a hidden one, a highlight, move or dim of a hidden one fail.
**  What the steps say becomes paragraphs of the speaker notes, `[n] ...`
**  for step n (`[Trigger n] ...` for the sequence a click on `Trigger`
**  starts), in place of the ones a former anim.explain of the sequence
**  wrote; the other paragraphs stay.
*/

import { PptcError } from "../../infra/errors.js"
import type { AnimExplainOp } from "../../schema/ops.js"
import type { AnimStep, AnimType, Ease, ElementAddress, ExplainHighlight, ExplainMove, ExplainSend, ExplainStep,
    ExplainTarget, Paragraph, RichText } from "../../schema/payloads.js"
import { effectParams, findEffect } from "../anim/effects.js"
import type { Frame } from "../model.js"
import { replaceRichText } from "../text-replace.js"
import type { LintWarning } from "../lint.js"
import { dropSteps, dropEdits, elementKey, fileStep, slideAddrOf, type AnimElement, type PlanContext, type OpHandler, type MotionPath,
    type PlannedAnimSeq, type PlannedAnimStep, type PlannedElement, type PlannedMotion, type SlidePlanEntry } from "./registry.js"
import { resolveEntry } from "./fill-common.js"
import { addressPath, addressText, allElements, editableShapes, nameMatches, plannedOf, siblings, topPlanned,
    type Found } from "./address.js"
import { dropAnimsOf, fileAdd, frameOf, planStep, resolveAnim, sequenceEffects, sequenceOf, type AnimResolved,
    type MoveEnd } from "./anim.js"
import { coveredText } from "./elements.js"

/**  the defaults of the actions: show and hide fade in 0.5 s, a
     highlight colours in accent2 within 0.5 s, a move takes 1 s and
     eases in and out, a dim makes 60 % transparent  */
const SHOW = { effect: "fade", duration: 0.5 }
const HIDE = { effect: "fade", duration: 0.5 }
const HIGHLIGHT = { color: "accent2", duration: 0.5 }
const MOVE = { duration: 1, ease: "smooth" as Ease }
const DIM = { amount: 60 }

/**  a sent packet zooms in at the connector's start and out at its end,
     0.25 s each  */
const SEND_SHOW = { effect: "zoom", dir: "in", duration: 0.25 }
const SEND_HIDE = { effect: "zoom", dir: "out", duration: 0.25 }

/**  the arrival ring: a circle of 0.3 in with a 3 pt line (accent2, no
     tint) that jumps to the arrival in 0.01 s, then grows to 400 % in
     0.6 s (put back to its size when done) and fades out in the second
     part of the grow -- from 40 % of it, in 0.36 s: a clear pulse ring  */
const RIPPLE = { color: "accent2", size: 0.3, line: 3, jump: 0.01, grow: 400, duration: 0.6, fadeAfter: 0.24, fade: 0.36 }

/**  the name of the arrival-ring helper of the main sequence; a
     trigger's is `PptcRipple <trigger>`  */
export const RIPPLE_HELPER = "PptcRipple"

/**
 *  Whether a name is one of the arrival-ring helpers anim.explain adds.
 *
 *  @param name - the element's name
 *  @returns true for `PptcRipple` and `PptcRipple <trigger>`
 */
export const isRippleHelper = (name: string): boolean => name === RIPPLE_HELPER || name.startsWith(`${RIPPLE_HELPER} `)

/**  the effect of a motion path: its own path drawn per move  */
const MOTION = "lineRight"

/**  one effect of an expanded step, before it is planned  */
interface Expanded {
    /**  the action it comes from, for the checks and messages  */
    action: "show" | "hide" | "highlight" | "move" | "reset" | "dim" | "undim" | "send"
    step: AnimStep
    motion?: MotionPath
    /**  a reset of an existing element: to its own fill as the slide
         gives it  */
    ownFill?: true
    /**  seconds after the step's start: a send's exit and arrival, the
         highlights of a step with a send  */
    delay?: number
    /**  the element, resolved here (the ring helper, the element a
         packet arrives at): the step's target is not read  */
    resolved?: AnimResolved
    /**  the packet of the send an arrival belongs to  */
    of?: AnimElement
}

/**  one show or hide of a step after planning: its element, the
     paragraphs (null: the whole element)  */
interface Visibility {
    action: "show" | "hide"
    el: AnimElement
    label: string
    paras: number[] | null
}

/**  an action of a step on an element: what it does to it  */
interface Actor {
    step: number
    el: AnimElement
    label: string
    what: "move" | "highlight" | "dim" | "undim" | "arrive"
}

/**  an effect as a default or an item gives it  */
type EffectGiven = { effect?: string | undefined, dir?: string | undefined, duration?: number | undefined } | undefined

/**  the effect of a show or hide (or a send's entrance and exit) as given,
     checked against the catalogue: an effect given leaves the fallback's
     option and duration  */
const visibilityEffect = (type: AnimType, given: EffectGiven, fallback: { effect: string, dir?: string, duration: number },
    name: string): { effect: string, dir?: string, duration?: number } => {
    const effect = given?.effect ?? fallback.effect
    const dir = given?.dir ?? (given?.effect === undefined ? fallback.dir : undefined)
    const ref = findEffect(type, effect, dir)
    if (typeof ref === "string")
        throw new PptcError("E_SCHEMA", `${name}: ${ref}`)
    const timed = effectParams(ref).duration
    if (given?.duration !== undefined && !timed)
        throw new PptcError("E_SCHEMA", `${name}: ${type} effect '${effect}' has no duration of its own -- leave 'duration' out`)
    const duration = given?.duration ?? (given?.effect === undefined ? fallback.duration : undefined)
    return { effect, ...dir !== undefined && { dir }, ...timed && duration !== undefined && { duration } }
}

/**  the effect of one show or hide item: its own (`effect`, `dir`,
     `duration`: an effect of its own replaces the default one, an option
     or duration alone applies to it), else the default  */
const itemEffect = (type: AnimType, item: ExplainTarget, given: EffectGiven, fallback: { effect: string, duration: number },
    standard: { effect: string, dir?: string, duration?: number }, name: string): { effect: string, dir?: string, duration?: number } => {
    if (typeof item === "string" || Array.isArray(item) || (item.effect === undefined && item.dir === undefined && item.duration === undefined))
        return standard
    const own = item.effect !== undefined ? { effect: item.effect, dir: item.dir, duration: item.duration }
        : { ...given, ...item.dir !== undefined && { dir: item.dir }, ...item.duration !== undefined && { duration: item.duration } }
    return visibilityEffect(type, own, fallback, name)
}

/**  the address of a show or hide target  */
const targetOf = (target: ExplainTarget): AnimStep["target"] =>
    typeof target === "string" || Array.isArray(target) ? target
        : target.paragraph === undefined ? target.el : { el: target.el, paragraph: target.paragraph }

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

/**  what an expansion needs beyond the op: the sequence's ring helper,
     resolved (or added) on first use  */
interface Context {
    ripple: () => AnimResolved
}

/**
 *  Expand the steps into the effects of a sequence (anim.set steps) and
 *  plan them: the targets resolved, the effects checked.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param op - the op
 *  @param seq - the sequence
 *  @param helper - the sequence's ring helper on demand
 *  @returns the planned effects in order
 *  @throws PptcError E_SCHEMA for an invalid step or default,
 *          E_ADDR_NOTFOUND / E_ADDR_AMBIGUOUS for an address
 */
const expand = (ctx: PlanContext, entry: SlidePlanEntry, op: AnimExplainOp, seq: PlannedAnimSeq, helper: Context): PlannedAnimStep[] => {
    const defaults = op.defaults ?? {}
    const show = visibilityEffect("entrance", defaults.show, SHOW, "defaults.show")
    const hide = visibilityEffect("exit", defaults.hide, HIDE, "defaults.hide")
    const color = defaults.highlight?.color ?? HIGHLIGHT.color
    const colorDuration = defaults.highlight?.duration ?? HIGHLIGHT.duration
    const moveDuration = defaults.move?.duration ?? MOVE.duration
    const moveEase = defaults.move?.ease ?? MOVE.ease
    const dimAmount = defaults.dim?.amount ?? DIM.amount
    const send = { duration: moveDuration, show: visibilityEffect("entrance", defaults.send?.show, SEND_SHOW, "defaults.send.show"),
        hide: visibilityEffect("exit", defaults.send?.hide, SEND_HIDE, "defaults.send.hide"), pulse: defaults.highlight?.duration }

    const planned: PlannedAnimStep[] = []
    const shows: Visibility[][] = []
    /*  appended: the moves start where the sequence leaves the elements  */
    const moved = op.mode === "append" ? priorMoves(ctx, entry, seq) : new Map<AnimElement, MoveEnd>()
    const movers: { step: number, el: AnimElement, label: string }[] = []
    const actors: Actor[] = []
    const sent: { step: number, el: AnimElement, label: string }[] = []
    /*  the colour highlights of the previous step, reset by this one  */
    let held: { address: ElementAddress, el: AnimResolved, fill: string }[] = []

    op.steps.forEach((step: ExplainStep, i) => {
        const where = `steps[${i}]`
        try {
            const effects: Expanded[] = []
            for (const [ k, target ] of (step.show ?? []).entries())
                effects.push({ action: "show", step: { target: targetOf(target), type: "entrance",
                    ...itemEffect("entrance", target, defaults.show, SHOW, show, `show[${k}]`) } })
            for (const [ k, target ] of (step.hide ?? []).entries())
                effects.push({ action: "hide", step: { target: targetOf(target), type: "exit",
                    ...itemEffect("exit", target, defaults.hide, HIDE, hide, `hide[${k}]`) } })
            for (const [ action, list ] of [ [ "dim", step.dim ], [ "undim", step.undim ] ] as const)
                for (const address of list ?? []) {
                    const el = resolveAnim(ctx, entry, address)
                    actors.push({ step: i, el: el.el, label: el.label, what: action })
                    effects.push({ action, step: { target: address, type: "emphasis", effect: "transparency",
                        amount: action === "dim" ? dimAmount : 0 } })
                }
            /*  the packets travel; what arrives plays when they are there  */
            const sends = listOf<ExplainSend>(step.send)
            if (sends.filter((x) => (x.arrive ?? "ripple") === "ripple").length > 1)
                throw new PptcError("E_SCHEMA", "two sends arrive with a ring in one step -- the ring helper shows one ring at a time: "
                    + "give the others 'arrive': 'pulse' or 'none', or send them in steps of their own")
            for (const x of sends)
                effects.push(...planSend(ctx, entry, x, { ...send, ease: x.ease ?? moveEase }, i, sent, actors, helper))
            const arrival = sends.length > 0 ? moveDuration : 0
            const highlighted: { address: ElementAddress, el: AnimResolved, fill: string }[] = []
            for (const h of listOf<ExplainHighlight>(step.highlight)) {
                const el = resolveAnim(ctx, entry, h.el)
                actors.push({ step: i, el: el.el, label: el.label, what: "highlight" })
                if (h.style === "pulse") {
                    effects.push({ action: "highlight", step: { target: h.el, type: "emphasis", effect: "flashBulb",
                        ...defaults.highlight?.duration !== undefined && { duration: defaults.highlight.duration } },
                    ...arrival > 0 && { delay: arrival } })
                    continue
                }
                const fill = fillOf(entry, el)
                if (fill === null)
                    throw new PptcError("E_SCHEMA", `highlight '${el.label}' (style 'color') needs an element with a solid fill of its own `
                        + "to return to -- give it a fill (el.add / el.set 'fill'), or highlight it with style 'pulse'")
                highlighted.push({ address: h.el, el, fill })
                effects.push({ action: "highlight", step: { target: h.el, type: "emphasis", effect: "changeFillColor", color: h.color ?? color,
                    duration: colorDuration }, ...arrival > 0 && { delay: arrival } })
            }
            for (const m of listOf<ExplainMove>(step.move))
                effects.push(planMove(ctx, entry, m, { duration: moveDuration, ease: m.ease ?? moveEase }, movers, i, moved))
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
                const delay = (step.wait ?? 0) + (fx.delay ?? 0)
                const one: AnimStep = { ...fx.step, start: n > 0 ? "with" : step.wait === undefined ? "click" : "after",
                    ...delay > 0 && { delay } }
                const done = planStep(ctx, entry, one, null, fx.resolved)
                if (fx.motion !== undefined)
                    done.motion = { ...fx.motion, first: false }
                if (fx.ownFill === true)
                    done.ownFill = true
                if (fx.of !== undefined)
                    done.of = fx.of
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
    /*  appended: the steps start from what the sequence leaves visible
        and dimmed  */
    const prior = op.mode === "append" ? priorVisibility(ctx, entry, seq) : { whole: new Map(), paras: new Map(), dimmed: new Map() }
    checkSent(sent, shows, [ ...movers.map((m) => ({ ...m, what: "move" as const })), ...actors ], prior)
    checkVisibility(shows, [ ...movers.map((m) => ({ ...m, what: "move" as const })), ...actors.filter((a) => a.what !== "undim") ], prior)
    checkDims(actors.filter((a) => a.what === "dim" || a.what === "undim"), prior)

    /*  the first move of an element starts from its place -- or, when
        the sequence appended to moved it, from where its last motion
        path left it (the engine continues an earlier anim.explain's
        moves of the document by itself); a send starts at its
        connector, a ring jumps from its place  */
    const seen = new Set<AnimElement>()
    for (const step of planned)
        if (step.motion !== undefined && step.motion.kind !== "send" && step.motion.kind !== "ripple" && !seen.has(step.target)) {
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

/**  an element of a move or a send: a top-level one -- or a group's
     child -- with a frame of its own (the engine draws the path from it),
     no connector  */
const moverOf = (ctx: PlanContext, entry: SlidePlanEntry, address: ElementAddress, what: "moves" | "sends"): AnimResolved => {
    const mover = resolveAnim(ctx, entry, address)
    const kind = typeof mover.el === "string" ? mover.found?.shape.type : mover.el.spec.type
    if (kind === "connector")
        throw new PptcError("E_SCHEMA", `'${mover.label}' is a connector: an explainer ${what} shapes, textboxes, pictures`
            + `${what === "sends" ? " and groups" : ""}`)
    const found = mover.found
    if (found !== null && found.shape.frame === null && !entry.edits.some((e) => e.name === found.key && e.set.frame !== undefined))
        throw new PptcError("E_SCHEMA", `'${mover.label}' takes its frame from the layout: give it one of its own (el.set frame) before `
            + `it ${what === "moves" ? "moves" : "is sent"}`)
    return mover
}

/**  the connector a move or a send follows (straight, elbow, curved)  */
const connectorOf = (ctx: PlanContext, entry: SlidePlanEntry, address: ElementAddress): AnimResolved => {
    const connector = resolveAnim(ctx, entry, address)
    if (typeof connector.el === "string" ? connector.found?.shape.type !== "connector" : connector.el.spec.type !== "connector")
        throw new PptcError("E_SCHEMA", `'${connector.label}' is no connector: 'along' follows a connector (straight, elbow or curved) `
            + "-- name one (el.add type 'connector')")
    return connector
}

/**
 *  Plan one move: its element resolved, its effect a motion path with
 *  the path left to the engine; along a connector, the connector checked
 *  and the element (a top-level one with a frame of its own when the
 *  move puts it on the connector's start).
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param move - the move as given
 *  @param timing - its duration in seconds and its ease
 *  @param movers - the moves so far (appended to)
 *  @param step - the step's position
 *  @param moved - where the sequence appended to leaves the elements it
 *                 moved
 *  @returns the expanded effect
 *  @throws PptcError E_SCHEMA when the sequence appended to moved the
 *          element on a path pptc cannot follow
 */
const planMove = (ctx: PlanContext, entry: SlidePlanEntry, move: ExplainMove, timing: { duration: number, ease: Ease },
    movers: { step: number, el: AnimElement, label: string }[], step: number, moved: Map<AnimElement, MoveEnd>): Expanded => {
    const mover = moverOf(ctx, entry, move.el, "moves")
    const before = moved.get(mover.el)
    if (typeof before === "object" && "unknown" in before)
        throw new PptcError("E_SCHEMA", `'${mover.label}' was moved before in the sequence appended to, on ${before.unknown} -- pptc `
            + "cannot tell where that leaves it, so an appended move would start from the wrong place: explain the sequence anew "
            + "(mode 'replace'), or append no move of it")
    const found = mover.found
    const first = !movers.some((m) => same(m.el, mover.el)) && before === undefined
    movers.push({ step, el: mover.el, label: mover.label })
    const effect: Expanded = { action: "move", step: { target: move.el, type: "path", effect: MOTION, duration: timing.duration,
        ease: timing.ease } }
    if ("to" in move) {
        const to = move.to
        effect.motion = "dx" in to || "dy" in to ? { kind: "by", dx: "dx" in to ? to.dx ?? 0 : 0, dy: "dy" in to ? to.dy ?? 0 : 0 }
            : { kind: "to", x: "x" in to ? to.x ?? null : null, y: "y" in to ? to.y ?? null : null }
        return effect
    }
    const connector = connectorOf(ctx, entry, move.along)
    if (first && found !== null && (found.parent !== null || found.shape.type === "placeholder"))
        throw new PptcError("E_SCHEMA", `'${mover.label}' moves along '${connector.label}' first, which puts it on the connector's `
            + "start: a top-level shape, textbox or picture (no placeholder, no group's child) moves so")
    effect.motion = { kind: "along", connector: connector.el, label: connector.label, reverse: move.reverse ?? false }
    return effect
}

/**
 *  The element a connector arrives at: the one its end (reverse: its
 *  start) is glued to, as the document leaves the slide so far.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param connector - the connector
 *  @param reverse - whether the packet travels from the end to the start
 *  @returns the element, null when that end is glued to nothing (or to
 *           an element that goes)
 */
const arrivalOf = (ctx: PlanContext, entry: SlidePlanEntry, connector: AnimResolved, reverse: boolean): AnimResolved | null => {
    const end = reverse ? "from" : "to"
    const existing = (key: string): AnimResolved | null => {
        const found = allElements(entry, editableShapes(ctx, entry)).find((f) => f.key === key && plannedOf(f) === null) ?? null
        return found === null ? null : { el: key, found, label: found.label }
    }
    if (typeof connector.el !== "string") {
        const target = connector.el.glue?.[end]?.target
        return target === undefined ? null : typeof target === "string" ? existing(target)
            : { el: target, found: null, label: target.rename ?? target.name ?? target.spec.type }
    }
    const glued = connector.found?.shape[end]
    return glued === undefined ? null : existing(elementKey(addressPath(glued.el)))
}

/**
 *  Plan one send: the packet's entrance at the connector's start, its
 *  path along the connector, its exit at the end and the arrival there
 *  (the ring helper's jump, appearance, growth and fade; or a pulse of
 *  the element the end is glued to).
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param x - the send as given
 *  @param fx - the travel time (seconds), the ease, the entrance and exit
 *              effects, the pulse's duration
 *  @param step - the step's position
 *  @param sent - the sends so far (appended to)
 *  @param actors - the actions so far (appended to: the pulse's element)
 *  @param helper - the sequence's ring helper on demand
 *  @returns the expanded effects
 *  @throws PptcError E_SCHEMA for a packet sent twice in one step, a
 *          pulse on an end glued to nothing
 */
const planSend = (ctx: PlanContext, entry: SlidePlanEntry, x: ExplainSend, fx: { duration: number, ease: Ease,
    show: AnimStepEffect, hide: AnimStepEffect, pulse: number | undefined }, step: number,
    sent: { step: number, el: AnimElement, label: string }[], actors: Actor[], helper: Context): Expanded[] => {
    const packet = moverOf(ctx, entry, x.el, "sends")
    if (sent.some((s) => s.step === step && same(s.el, packet.el)))
        throw new PptcError("E_SCHEMA", `'${packet.label}' is sent twice in one step -- send it again in a later step, or send another `
            + "packet")
    sent.push({ step, el: packet.el, label: packet.label })
    const connector = connectorOf(ctx, entry, x.along)
    const reverse = x.reverse ?? false
    const target = arrivalOf(ctx, entry, connector, reverse)
    const out: Expanded[] = [
        { action: "send", step: { target: x.el, type: "entrance", ...fx.show } },
        { action: "send", step: { target: x.el, type: "path", effect: MOTION, duration: fx.duration, ease: fx.ease },
            motion: { kind: "send", connector: connector.el, label: connector.label, reverse } },
        { action: "send", step: { target: x.el, type: "exit", ...fx.hide }, delay: fx.duration }
    ]
    const arrive = x.arrive ?? "ripple"
    if (arrive === "pulse") {
        if (target === null)
            throw new PptcError("E_SCHEMA", `'${connector.label}' is glued to nothing at its ${reverse ? "start" : "end"}: 'arrive': 'pulse' `
                + "pulses the element a packet arrives at -- glue that end to it (el.add connector 'from'/'to' {el, side}), or arrive "
                + "with 'ripple'")
        actors.push({ step, el: target.el, label: target.label, what: "arrive" })
        out.push({ action: "send", step: { target: target.label, type: "emphasis", effect: "flashBulb",
            ...fx.pulse !== undefined && { duration: fx.pulse } }, delay: fx.duration, resolved: target, of: packet.el })
    }
    else if (arrive === "ripple") {
        const ring = helper.ripple()
        const at = fx.duration + RIPPLE.jump
        const of = packet.el
        out.push(
            { action: "send", step: { target: ring.label, type: "entrance", effect: "appear" }, delay: at, resolved: ring, of },
            { action: "send", step: { target: ring.label, type: "path", effect: MOTION, duration: RIPPLE.jump, ease: "linear" },
                delay: fx.duration, resolved: ring, of,
                motion: { kind: "ripple", connector: connector.el, label: connector.label, reverse, target: target?.el ?? null } },
            { action: "send", step: { target: ring.label, type: "emphasis", effect: "growShrink", amount: RIPPLE.grow,
                duration: RIPPLE.duration, rewind: true }, delay: at, resolved: ring, of },
            { action: "send", step: { target: ring.label, type: "exit", effect: "fade", duration: RIPPLE.fade },
                delay: at + RIPPLE.fadeAfter, resolved: ring, of })
    }
    return out
}

/**  an effect of a show or hide as checked  */
type AnimStepEffect = { effect: string, dir?: string, duration?: number }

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
const rippleHelper = (ctx: PlanContext, entry: SlidePlanEntry, name: string, color: string | undefined): AnimResolved => {
    const found = helperOf(ctx, entry, name)
    if (found === "foreign")
        throw new PptcError("E_SCHEMA", `the slide has an element named '${name}' that is no arrival ring of pptc (pptc names its ring `
            + "helper so) -- rename that element (el.set rename), or send with 'arrive': 'pulse' or 'none'")
    /*  a helper reused comes to the front again: no shape added since
        covers its rings  */
    if (found !== null && "planned" in found) {
        if (color !== undefined && found.planned.spec.type === "shape")
            found.planned.spec.border = color
        fileStep(entry, { kind: "zOrder", target: found.planned, zOrder: "front" })
        return { el: found.planned, found: null, label: name }
    }
    if (found !== null) {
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

/**  the slide's top-level element of a ring helper's name as the
     document leaves it: the helper -- planned by an explainer under its
     exact name, or an existing shape without text --, `foreign` for
     another element of that name, null for none  */
const helperOf = (ctx: PlanContext, entry: SlidePlanEntry, name: string): { planned: PlannedElement } | { found: Found } | "foreign"
    | null => {
    const shapes = editableShapes(ctx, entry)
    const planned = topPlanned(entry, shapes).find((e) => (e.rename ?? e.name) === name)
    if (planned !== undefined)
        return planned.rename === name && planned.spec.type === "shape" && planned.spec.text === undefined ? { planned } : "foreign"
    const found = siblings(entry, shapes, null).find((f) => f.name === name && plannedOf(f) === null)
    if (found === undefined)
        return null
    return found.shape.type === "shape" && (found.shape.text ?? "") === "" ? { found } : "foreign"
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
    const shapes = editableShapes(ctx, entry)
    const all = [ ...topPlanned(entry, shapes).map((e) => e.rename ?? e.name ?? ""), ...siblings(entry, shapes, null).map((f) => f.name) ]
    for (const name of [ ...new Set(all) ].filter((n) => names === null ? isRippleHelper(n) : names.includes(n))) {
        const found = helperOf(ctx, entry, name)
        if (found === null || found === "foreign")
            continue
        if ("planned" in found) {
            dropAnimsOf(entry, (el) => el === found.planned)
            dropSteps(entry, (s) => (s.kind === "add" && s.element === found.planned)
                || (s.kind === "zOrder" && s.target === found.planned))
            continue
        }
        dropAnimsOf(entry, (el) => el === found.found.key)
        dropEdits(entry, found.found.key)
        fileStep(entry, { kind: "remove", name: found.found.key, helper: true })
    }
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
const adoptRippleHelper = (ctx: PlanContext, entry: SlidePlanEntry, seq: PlannedAnimSeq, name: string): void => {
    if (seq.kind === "main" || helperOf(ctx, entry, name) !== null)
        return
    const shapes = editableShapes(ctx, entry)
    const names = [ ...topPlanned(entry, shapes).map((e) => e.rename ?? e.name ?? ""), ...siblings(entry, shapes, null).map((f) => f.name) ]
    const effects = sequenceEffects(ctx, entry, new Map(allElements(entry, shapes).map((f) => [ f.key, f ])))
    for (const other of new Set(names.filter((n) => isRippleHelper(n) && n !== RIPPLE_HELPER && n !== name))) {
        const found = helperOf(ctx, entry, other)
        if (found === null || found === "foreign")
            continue
        const el = "planned" in found ? found.planned : found.found.key
        if (!effects.some((e) => e.el === el && e.seq === seq.el))
            continue
        if ("planned" in found) {
            found.planned.name = name
            found.planned.rename = name
        }
        else {
            const f = found.found
            entry.renamed.set(f.key, name)
            fileStep(entry, { kind: "edit", edit: { name: f.key, ...f.shape.id > 0 && { id: f.shape.id }, set: { rename: name } } })
        }
        return
    }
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
    const shapes = editableShapes(ctx, entry)
    const names = [ ...topPlanned(entry, shapes).map((e) => e.rename ?? e.name ?? ""), ...siblings(entry, shapes, null).map((f) => f.name) ]
        .filter(isRippleHelper)
    if (names.length === 0)
        return
    const effects = sequenceEffects(ctx, entry, new Map(allElements(entry, shapes).map((f) => [ f.key, f ])))
    for (const name of new Set(names)) {
        const found = helperOf(ctx, entry, name)
        if (found === null || found === "foreign")
            continue
        const el = "planned" in found ? found.planned : found.found.key
        if (!effects.some((e) => e.el === el))
            dropRippleHelpers(ctx, entry, [ name ])
    }
}

/**  what is visible as a sequence leaves it: elements and paragraphs
     by whether its last show or hide of them is a show; elements by
     whether its last transparency of them dims them  */
interface Shown {
    whole: Map<AnimElement, boolean>
    paras: Map<AnimElement, Map<number, boolean>>
    dimmed: Map<AnimElement, boolean>
}

/**
 *  What a sequence leaves visible as the document leaves it so far (its
 *  effects as read, cleared and planned): the elements and paragraphs it
 *  shows or hides, by its last entrance or exit of them, and the
 *  elements it dims, by its last transparency of them. The paragraphs a
 *  planned `each` builds are left out (they are known when the text is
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
    const shown: Shown = { whole: new Map(), paras: new Map(), dimmed: new Map() }
    const effects = sequenceEffects(ctx, entry, found).filter((x) => x.seq === key)
    for (const e of effects)
        if (e.dim !== undefined)
            shown.dimmed.set(e.el, e.dim)
    for (const e of effects.filter((x) => x.type === "entrance" || x.type === "exit"))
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
 *  @param actors - the highlights, moves, dims and pulses on arrival with
 *                  their steps
 *  @param prior - what the sequence the steps append to leaves visible
 *                 (elements and paragraphs it shows or hides)
 *  @throws PptcError E_SCHEMA naming the step and the element
 */
const checkVisibility = (steps: Visibility[][], actors: Actor[], prior: Shown): void => {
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
                fail(i, `'${a.label}' is hidden at this step -- show it before (or in) the step that ${VERBS[a.what]}`)
    })
}

/**  what an action does to its element, as messages say it  */
const VERBS: Readonly<Record<Actor["what"], string>> = { move: "moves it", highlight: "highlights it", dim: "dims it",
    undim: "undims it", arrive: "pulses it on arrival" }

/**
 *  Check the sends: an element that is sent is only ever sent -- its send
 *  shows it, carries it and hides it again, so a show, hide, move,
 *  highlight or dim of it would clash --, and it is hidden before each
 *  send (appended: the sequence leaves it hidden).
 *
 *  @param sent - the sends with their steps
 *  @param shows - the shows and hides per step
 *  @param actors - the other actions with their steps
 *  @param prior - what the sequence the steps append to leaves visible
 *  @throws PptcError E_SCHEMA naming the step and the element
 */
const checkSent = (sent: { step: number, el: AnimElement, label: string }[], shows: Visibility[][], actors: Actor[], prior: Shown): void => {
    const sends = new Map(sent.map((s) => [ s.el, s ]))
    const others = [ ...shows.flatMap((step, i) => step.map((v) => ({ step: i, el: v.el, label: v.label, what: v.action }))), ...actors ]
        .sort((a, b) => a.step - b.step)
    for (const o of others) {
        const s = sends.get(o.el)
        if (s !== undefined)
            throw new PptcError("E_SCHEMA", `steps[${o.step}]: '${o.label}' is sent in steps[${s.step}] -- an element that is sent is only `
                + `ever sent (its send shows it, carries it and hides it): leave it out of '${o.what}', `
                + "or send a copy of it")
    }
    for (const s of sent)
        if (prior.whole.get(s.el) === true)
            throw new PptcError("E_SCHEMA", `steps[${s.step}]: '${s.label}' is visible at this step -- a packet is hidden until its send: `
                + "hide it in the sequence before, or send another element")
}

/**
 *  Check the dims: a dim needs its element not dimmed, an undim needs it
 *  dimmed (appended: as the sequence leaves it), an element is dimmed or
 *  undimmed once per step.
 *
 *  @param actions - the dims and undims with their steps, in step order
 *  @param prior - what the sequence the steps append to leaves dimmed
 *  @throws PptcError E_SCHEMA naming the step and the element
 */
const checkDims = (actions: Actor[], prior: Shown): void => {
    const dimmed = new Map(prior.dimmed)
    const steps = new Map<number, AnimElement[]>()
    for (const a of actions) {
        const fail = (message: string): never => {
            throw new PptcError("E_SCHEMA", `steps[${a.step}]: ${message}`)
        }
        const done = steps.get(a.step) ?? []
        if (done.includes(a.el))
            fail(`'${a.label}' is dimmed or undimmed twice in one step -- do one of them per step`)
        steps.set(a.step, [ ...done, a.el ])
        if (a.what === "dim" && dimmed.get(a.el) === true)
            fail(`'${a.label}' is dimmed already at this step -- undim it first (undim makes it opaque again)`)
        if (a.what === "undim" && dimmed.get(a.el) !== true)
            fail(`'${a.label}' is not dimmed at this step -- dim it before you undim it`)
        dimmed.set(a.el, a.what === "dim")
    }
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
    const isMove = (s: PlannedAnimStep): boolean => s.motion !== undefined && s.motion.kind !== "send" && s.motion.kind !== "ripple"
    const moved = [ ...new Set(planned.filter(isMove).map((s) => s.target)) ]
    for (const el of moved) {
        if (planned.findLast((s) => s.target === el && s.part === null)?.type === "exit")
            continue
        const moves = planned.filter((s) => s.target === el && isMove(s))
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
            if (frame === null || motion.kind !== "by" && motion.kind !== "to") {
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
     expanded into the effects of a sequence and the speaker notes; the
     sequence's ring helper added when a send needs it, removed when a
     replacing explainer has no ring  */
export const animExplain: OpHandler<AnimExplainOp> = {
    name: "anim.explain",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const seq = sequenceOf(ctx, entry, op.on)
        const name = op.on === undefined || op.on === "main" ? RIPPLE_HELPER : `${RIPPLE_HELPER} ${addressText(op.on.click)}`
        adoptRippleHelper(ctx, entry, seq, name)
        let ring: AnimResolved | null = null
        const planned = expand(ctx, entry, op, seq, { ripple: () => {
            ring ??= rippleHelper(ctx, entry, name, op.defaults?.send?.ripple?.color)
            return ring
        } })
        const notes = explainNotes(ctx, entry, op)
        if (op.mode === "replace") {
            if (ring === null)
                dropRippleHelpers(ctx, entry, [ name ])
            fileStep(entry, { kind: "anim", anim: { action: "clear", seq, target: null } })
        }
        const before = ctx.plan.warnings.length
        fileAdd(ctx, entry, seq, planned)
        /*  a packet sent again (an element hidden again) warns once  */
        const added = ctx.plan.warnings.splice(before)
        ctx.plan.warnings.push(...added.filter((w, k) => added.findIndex((o) => o.code === w.code && o.message === w.message) === k))
        ctx.plan.warnings.push(...lintMoves(ctx, entry, planned))
        if (notes !== null)
            setNotes(entry, notes)
    }
}
