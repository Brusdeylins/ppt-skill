/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/timing: a slide's animations as a flat list of effects and back.
**  The writer appends effects to a sequence the way PowerPoint nests them
**  (ECMA-376 Part 1, 19.5): the root time node holds the main sequence and
**  the interactive sequences (a shape's click starts one); a sequence
**  holds click groups, a click group holds time groups (an effect after
**  the previous one starts a new one, delayed by the end of the last), a
**  time group holds the effects -- each one a catalogue template
**  (core/anim/catalogue, PowerPoint's own XML) with its target, timing
**  and parameters filled in -- and the build list holds one entry per
**  build group of a shape. The reader turns a timing back into the flat
**  list: every effect with its start (click, with, after), target and
**  timing. What exists is never rewritten: effects are appended, time
**  node ids continue above the highest one.
*/

import type { Document, Element } from "@xmldom/xmldom"
import { PptcError } from "../infra/errors.js"
import { effectOfPreset, templateBody, type EffectRef, type EffectTemplate } from "../core/anim/effects.js"
import { NS_A, NS_P, childOf, childrenOf, colorElement, elements, parseXml } from "./xml.js"

/**  how an effect starts: on a click, with the previous one, after it  */
export type EffectStart = "click" | "with" | "after"

/**  what of a shape an effect animates  */
export type TargetPart =
    /**  the shape's background (a paragraph build's shape)  */
    | { kind: "bg" }
    /**  a range of paragraphs (0-based, inclusive)  */
    | { kind: "para", st: number, end: number }
    /**  a part of a chart: a series, a category, ... (PowerPoint's
         indices: -1 all, -3 background, -4 every one of the other axis)  */
    | { kind: "chart", series: number, category: number, step: string }

/**  how many paragraphs, series and categories an element has (absent:
     not counted)  */
export interface PartCounts {
    paragraphs?: number
    series?: number
    categories?: number
}

/**
 *  Whether the part of an effect's target lies beyond what its element
 *  has: a paragraph range reaching past its last paragraph, a series or
 *  category of a chart past its last one (PowerPoint's negative indices
 *  -- all, background, every one -- never do).
 *
 *  @param part - the part, null for the whole shape
 *  @param counts - what the element has
 *  @returns true when the part does not exist
 */
export const partBeyond = (part: TargetPart | null, counts: PartCounts): boolean =>
    part !== null && (part.kind === "para" ? counts.paragraphs !== undefined && part.end >= counts.paragraphs
        : part.kind === "chart" && ((counts.series !== undefined && part.series >= counts.series)
            || (counts.categories !== undefined && part.category >= counts.categories)))

/**  the target of an effect: a shape id and the part of it  */
export interface EffectTarget {
    spid: string
    part: TargetPart | null
}

/**  one effect as the writer takes it and the reader gives it  */
export interface EffectSpec {
    /**  the catalogue effect  */
    ref: EffectRef
    target: EffectTarget
    start: EffectStart
    /**  delay after its start, ms  */
    delay: number
    /**  duration in ms, null: the template's  */
    duration: number | null
    /**  `repeatCount` as written (thousandths, or `indefinite`), null: once  */
    repeat: string | null
    autoRev: boolean
    rewind: boolean
    /**  the target colour, amount and path; null: the template's  */
    color: string | null
    amount: number | null
    path: string | null
    /**  the build group, null: a fresh one per effect group (writer)  */
    grpId: number | null
    /**  the build entry as read (`bldP` / `bldGraphic` XML), null: from
         the template and the target (writer)  */
    build: string | null
    /**  the target colour as a colour element to copy (writer: an
         element's own fill, a theme colour with its modifiers), in place
         of `color`  */
    colorEl?: Element
    /**  how a motion path moves: `smooth` (accel and decel 50 %, as the
         catalogue's paths), `linear` (neither); absent: the template's
         (writer), another smoothing (reader)  */
    ease?: "smooth" | "linear"
}

/**  an effect as read from a slide: its spec when the catalogue knows its
     preset, else its preset and start  */
export interface ReadEffect {
    /**  the effect's `p:par`  */
    node: Element
    /**  the preset class, id and subtype as written  */
    cls: string
    presetId: number
    presetSubtype: number
    start: EffectStart
    /**  the target of its first behaviour, null when none names a shape  */
    target: EffectTarget | null
    /**  the full spec, null for an effect the catalogue does not know  */
    spec: EffectSpec | null
}

/**  a sequence: the main one, or the interactive one of a trigger shape  */
export type SequenceRef = { kind: "main" } | { kind: "trigger", spid: string }

/**  the sequences of a slide as read, in document order  */
export interface ReadTiming {
    main: ReadEffect[]
    triggers: { spid: string, effects: ReadEffect[] }[]
}

/**  the effect node types by start  */
const NODE_TYPE: Readonly<Record<EffectStart, string>> = { click: "clickEffect", with: "withEffect", after: "afterEffect" }

/**  the attributes of a common time node in schema order (CT_TLCommonTimeNodeData)  */
const CTN_ORDER = [ "id", "presetID", "presetClass", "presetSubtype", "dur", "repeatCount", "repeatDur", "spd", "accel", "decel",
    "autoRev", "restart", "fill", "syncBehavior", "tmFilter", "evtFilter", "display", "masterRel", "bldLvl", "grpId", "afterEffect",
    "nodeType", "nodePh" ]

/**  the common time node of a time container (`p:par`, `p:seq`)  */
const cTnOf = (node: Element | null): Element | null => childOf(node, [ "p:cTn" ])

/**  the delay of a time node's first start condition, NaN when none or
     not a number  */
const delayOf = (cTn: Element | null): number =>
    Number(childOf(childOf(cTn, [ "p:stCondLst" ]), [ "p:cond" ])?.getAttribute("delay") ?? "NaN")

/**  whether a `p:par` is an effect (its time node carries a preset class
     or an effect node type)  */
export const isEffectPar = (node: Element): boolean => {
    const cTn = node.nodeName === "p:par" ? cTnOf(node) : null
    return cTn !== null && (cTn.hasAttribute("presetClass") || /^(click|with|after)Effect$/.test(cTn.getAttribute("nodeType") ?? ""))
}

/**
 *  The latest end of an effect's behaviours (ms after the effect starts):
 *  the end of every time node with a finite duration, offset by the
 *  delays of the nodes it lies in.
 *
 *  @param effect - the effect's `p:par` or time node
 *  @returns the duration, 0 when none is finite
 */
export const effectSpan = (effect: Element): number => {
    let end = 0
    const walk = (node: Element, at: number): void => {
        for (const c of childrenOf(node)) {
            if (c.nodeName === "p:cTn") {
                const delay = delayOf(c)
                const begin = at + (Number.isFinite(delay) ? delay : 0)
                const dur = c.getAttribute("dur") ?? ""
                if (/^\d+$/.test(dur))
                    end = Math.max(end, begin + Number(dur))
                walk(c, begin)
            }
            else
                walk(c, at)
        }
    }
    const cTn = effect.nodeName === "p:cTn" ? effect : cTnOf(effect)
    walk(childOf(cTn, [ "p:childTnLst" ]) ?? (cTn as Element), 0)
    return end
}

/**  the time an effect takes from its start to its end: its delay, its
     behaviours' span times its repetitions (twice when it reverses)  */
const effectEnd = (par: Element): number => {
    const cTn = cTnOf(par)
    const delay = delayOf(cTn)
    const count = cTn?.getAttribute("repeatCount") ?? ""
    const times = /^\d+$/.test(count) ? Number(count) / 1000 : 1
    return (Number.isFinite(delay) ? delay : 0) + effectSpan(par) * times * (cTn?.getAttribute("autoRev") === "1" ? 2 : 1)
}

/**  the end of a time group in its click group: its start (the delay of
     its time node -- time groups start relative to their click group)
     and the latest end of its effects  */
const groupEnd = (timeGroup: Element): number => {
    const start = delayOf(cTnOf(timeGroup))
    return (Number.isFinite(start) ? start : 0) + Math.max(0, ...childrenOf(childOf(cTnOf(timeGroup), [ "p:childTnLst" ]), [ "p:par" ]).map(effectEnd))
}

/**  the highest time node id of a timing  */
const maxId = (timing: Element): number =>
    Math.max(0, ...elements(timing, "p:cTn").map((c) => Number(c.getAttribute("id") ?? "0")).filter(Number.isFinite))

/**  a fresh element in the presentation namespace  */
const p = (doc: Document, name: string, attrs: Record<string, string> = {}, ...children: Element[]): Element => {
    const el = doc.createElementNS(NS_P, `p:${name}`)
    for (const [ k, v ] of Object.entries(attrs))
        el.setAttribute(k, v)
    for (const c of children)
        el.appendChild(c)
    return el
}

/**  a start condition list with one delay  */
const startAfter = (doc: Document, delay: string): Element => p(doc, "stCondLst", {}, p(doc, "cond", { delay }))

/**  a time container (`p:par`) holding a time node with the given
     attributes, start conditions and an empty child list  */
const container = (doc: Document, attrs: Record<string, string>, conds: Element): Element =>
    p(doc, "par", {}, p(doc, "cTn", { id: "0", ...attrs }, conds, p(doc, "childTnLst")))

/**  the main sequence's slide-target conditions (previous, next)  */
const slideConds = (doc: Document, name: "prevCondLst" | "nextCondLst", evt: string): Element =>
    p(doc, name, {}, p(doc, "cond", { evt, delay: "0" }, p(doc, "tgtEl", {}, p(doc, "sldTgt"))))

/**  the shape target of a trigger condition  */
const shapeTarget = (doc: Document, spid: string): Element => p(doc, "tgtEl", {}, p(doc, "spTgt", { spid }))

/**  the timing of a slide, null when it has none  */
export const timingOf = (slide: Document): Element | null => {
    const root = slide.documentElement
    return root === null ? null : childOf(root, [ "p:timing" ])
}

/**  the root time node's child list of a timing, null when malformed  */
const rootList = (timing: Element): Element | null =>
    childOf(cTnOf(childOf(childOf(timing, [ "p:tnLst" ]), [ "p:par" ])), [ "p:childTnLst" ])

/**
 *  The timing of a slide, created when it has none: an empty root time
 *  node where the schema puts it -- after the colour mapping and the
 *  transition, before the extensions (a timing with a build list only
 *  gets its time node list).
 *
 *  @param slide - the slide DOM
 *  @returns the timing
 */
export const ensureTiming = (slide: Document): Element => {
    const root = slide.documentElement as Element
    const found = childOf(root, [ "p:timing" ])
    if (found !== null && rootList(found) !== null)
        return found
    if (found !== null && childOf(found, [ "p:tnLst" ]) !== null)
        throw new PptcError("E_ENGINE", "the slide's timing has no root time node -- its animations cannot be extended")
    const tnLst = p(slide, "tnLst", {}, p(slide, "par", {},
        p(slide, "cTn", { id: String(found === null ? 1 : maxId(found) + 1), dur: "indefinite", restart: "never", nodeType: "tmRoot" },
            p(slide, "childTnLst"))))
    if (found !== null) {
        found.insertBefore(tnLst, found.firstChild)
        return found
    }
    const timing = p(slide, "timing", {}, tnLst)
    root.insertBefore(timing, childOf(root, [ "p:extLst" ]))
    return timing
}

/**  the sequences of a timing: the main one and the interactive ones,
     each with its time node and trigger shape (null: the main one)  */
export const sequences = (timing: Element): { seq: Element, cTn: Element, trigger: string | null }[] =>
    childrenOf(rootList(timing), [ "p:seq" ]).flatMap((seq) => {
        const cTn = cTnOf(seq)
        const type = cTn?.getAttribute("nodeType")
        if (cTn === null || (type !== "mainSeq" && type !== "interactiveSeq"))
            return []
        const trigger = type === "mainSeq" ? null
            : elements(childOf(cTn, [ "p:stCondLst" ]) ?? cTn, "p:spTgt")[0]?.getAttribute("spid") ?? ""
        return [ { seq, cTn, trigger } ]
    })

/**
 *  The sequence of a timing (its `p:seq`), null when it has none.
 *
 *  @param timing - the timing
 *  @param ref - the sequence
 *  @returns the sequence
 */
export const findSequence = (timing: Element, ref: SequenceRef): Element | null =>
    sequences(timing).find((s) => ref.kind === "main" ? s.trigger === null : s.trigger === ref.spid)?.seq ?? null

/**  a sequence, created at the end of the root list when missing: the
     main sequence first (before the interactive ones), an interactive
     one started by a click on its trigger shape  */
const sequenceFor = (timing: Element, ref: SequenceRef, ids: () => string): Element => {
    const found = findSequence(timing, ref)
    if (found !== null)
        return found
    const doc = timing.ownerDocument as Document
    const list = rootList(timing) as Element
    if (ref.kind === "main") {
        const seq = p(doc, "seq", { concurrent: "1", nextAc: "seek" },
            p(doc, "cTn", { id: ids(), dur: "indefinite", nodeType: "mainSeq" }, p(doc, "childTnLst")),
            slideConds(doc, "prevCondLst", "onPrev"), slideConds(doc, "nextCondLst", "onNext"))
        list.insertBefore(seq, childrenOf(list, [ "p:seq" ])[0] ?? null)
        return seq
    }
    const seq = p(doc, "seq", { concurrent: "1", nextAc: "seek" },
        p(doc, "cTn", { id: ids(), restart: "whenNotActive", fill: "hold", evtFilter: "cancelBubble", nodeType: "interactiveSeq" },
            p(doc, "stCondLst", {}, p(doc, "cond", { evt: "onClick", delay: "0" }, shapeTarget(doc, ref.spid))),
            p(doc, "endSync", { evt: "end", delay: "0" }, p(doc, "rtn", { val: "all" })),
            p(doc, "childTnLst")),
        /*  the next click group plays on the next click on the trigger
            (not on the slide's advance)  */
        p(doc, "nextCondLst", {}, p(doc, "cond", { evt: "onClick", delay: "0" }, shapeTarget(doc, ref.spid))))
    list.appendChild(seq)
    return seq
}

/**  the part of a target as the children of its `p:spTgt`  */
const partElement = (doc: Document, part: TargetPart): Element => {
    switch (part.kind) {
        case "bg": return p(doc, "bg")
        case "para": return p(doc, "txEl", {}, p(doc, "pRg", { st: String(part.st), end: String(part.end) }))
        case "chart": {
            const chart = doc.createElementNS(NS_A, "a:chart")
            chart.setAttribute("seriesIdx", String(part.series))
            chart.setAttribute("categoryIdx", String(part.category))
            chart.setAttribute("bldStep", part.step)
            return p(doc, "graphicEl", {}, chart)
        }
    }
}

/**
 *  The one behaviour value an amount sets: a scale's `p:by` (percent x
 *  1000), a rotation's `by` (degrees x 60000), an opacity set's value
 *  (1 - transparency) -- null when an effect has none of them or more
 *  than one.
 *
 *  @param scope - the effect or its behaviours
 *  @returns the element carrying the value and its kind
 */
const amountOf = (scope: Element): { kind: "scale" | "rotate" | "opacity", el: Element } | null => {
    const scales = elements(scope, "p:animScale").flatMap((s) => childrenOf(s, [ "p:by" ]))
    const rots = elements(scope, "p:animRot").filter((r) => r.hasAttribute("by"))
    const sets = elements(scope, "p:set").filter((s) => elements(s, "p:attrName").some((a) => a.textContent === "style.opacity"))
        .flatMap((s) => elements(s, "p:strVal"))
    const found = [ ...scales.map((el) => ({ kind: "scale" as const, el })), ...rots.map((el) => ({ kind: "rotate" as const, el })),
        ...sets.map((el) => ({ kind: "opacity" as const, el })) ]
    return found.length === 1 ? found[0] ?? null : null
}

/**  a number as PowerPoint writes a fraction (no trailing zeros)  */
const fraction = (v: number): string => String(Number(v.toFixed(5)))

/**
 *  The behaviours of an effect from its template: the target and its
 *  part set, the durations scaled to the effect's (an instant set of 1 ms
 *  stays, a delay ending 1 ms before the template's end ends 1 ms before
 *  the new end -- as PowerPoint scales), the colour, amount and path.
 *
 *  @param doc - the slide DOM
 *  @param spec - the effect
 *  @returns the time node's children after its start condition
 */
const behaviours = (doc: Document, spec: EffectSpec): Element[] => {
    const holder = parseXml(`<x xmlns:p="${NS_P}" xmlns:a="${NS_A}">${templateBody(spec.ref.template)}</x>`).documentElement as Element
    for (const tgt of elements(holder, "p:spTgt")) {
        tgt.setAttribute("spid", spec.target.spid)
        if (spec.target.part !== null)
            tgt.appendChild(partElement(holder.ownerDocument as Document, spec.target.part))
    }
    const base = spec.ref.template.dur
    if (spec.duration !== null && base > 1 && spec.duration !== base) {
        const to = spec.duration
        for (const cTn of elements(holder, "p:cTn")) {
            const dur = cTn.getAttribute("dur") ?? ""
            if (/^\d+$/.test(dur) && dur !== "1")
                cTn.setAttribute("dur", String(Math.round(Number(dur) * to / base)))
            for (const cond of childrenOf(childOf(cTn, [ "p:stCondLst" ]), [ "p:cond" ])) {
                const delay = cond.getAttribute("delay") ?? ""
                if (/^\d+$/.test(delay) && delay !== "0")
                    cond.setAttribute("delay", String(Number(delay) === base - 1 ? to - 1 : Math.round(Number(delay) * to / base)))
            }
        }
    }
    if (spec.color !== null)
        for (const clr of elements(holder, "p:animClr")) {
            const to = childOf(clr, [ "p:to" ])
            if (to !== null) {
                while (to.firstChild !== null)
                    to.removeChild(to.firstChild)
                to.appendChild(spec.colorEl !== undefined ? (holder.ownerDocument as Document).importNode(spec.colorEl, true)
                    : colorElement(holder.ownerDocument as Document, spec.color))
            }
        }
    const amount = spec.amount === null ? null : amountOf(holder)
    if (amount !== null && spec.amount !== null)
        switch (amount.kind) {
            case "scale":
                amount.el.setAttribute("x", String(Math.round(spec.amount * 1000)))
                amount.el.setAttribute("y", String(Math.round(spec.amount * 1000)))
                break
            case "rotate":
                amount.el.setAttribute("by", String(Math.round(spec.amount * 60000)))
                break
            case "opacity":
                amount.el.setAttribute("val", fraction(1 - spec.amount / 100))
        }
    if (spec.path !== null)
        for (const motion of elements(holder, "p:animMotion"))
            if (motion.getAttribute("path") !== spec.path) {
                motion.setAttribute("path", spec.path)
                if (motion.hasAttribute("ptsTypes"))
                    motion.setAttribute("ptsTypes", "")
            }
    return childrenOf(holder).map((c) => doc.importNode(c, true) as Element)
}

/**  the effect time node's attributes in schema order  */
const effectAttrs = (spec: EffectSpec, grpId: number | null): Record<string, string> => {
    const t: EffectTemplate = spec.ref.template
    const attrs: Record<string, string> = { ...t.attrs, id: "0", presetID: String(t.id), presetClass: presetClassOf(spec),
        presetSubtype: String(t.sub), nodeType: NODE_TYPE[spec.start] }
    if (spec.repeat !== null)
        attrs.repeatCount = spec.repeat
    if (spec.autoRev)
        attrs.autoRev = "1"
    if (spec.rewind)
        attrs.fill = "remove"
    if (grpId !== null)
        attrs.grpId = String(grpId)
    /*  smooth start and end: half the time each, as PowerPoint writes
        its paths  */
    if (spec.ease === "smooth") {
        attrs.accel = EASE
        attrs.decel = EASE
    }
    else if (spec.ease === "linear") {
        delete attrs.accel
        delete attrs.decel
    }
    const out: Record<string, string> = {}
    for (const name of [ ...CTN_ORDER, ...Object.keys(attrs).filter((n) => !CTN_ORDER.includes(n)) ])
        if (attrs[name] !== undefined)
            out[name] = attrs[name]
    return out
}

/**  the acceleration and deceleration of a smooth motion path (50 % of
     its time each, as the catalogue's paths)  */
const EASE = "50000"

/**  how a motion path effect moves as its time node says: `smooth`
     (accel and decel 50 %), `linear` (neither), undefined for another
     smoothing or another effect  */
const easeOf = (cls: string, cTn: Element): "smooth" | "linear" | undefined => {
    if (cls !== "path")
        return undefined
    const accel = cTn.getAttribute("accel") ?? "0"
    const decel = cTn.getAttribute("decel") ?? "0"
    return accel === EASE && decel === EASE ? "smooth" : accel === "0" && decel === "0" ? "linear" : undefined
}

/**  the preset class of an effect's type  */
const presetClassOf = (spec: EffectSpec): string =>
    ({ entrance: "entr", emphasis: "emph", exit: "exit", path: "path" } as const)[spec.ref.type]

/**  the build groups a timing uses per shape id  */
const usedGroups = (timing: Element, spid: string): number[] => {
    const used: number[] = []
    for (const bld of childrenOf(childOf(timing, [ "p:bldLst" ])))
        if (bld.getAttribute("spid") === spid)
            used.push(Number(bld.getAttribute("grpId") ?? "0"))
    for (const par of elements(timing, "p:par").filter(isEffectPar)) {
        const grp = cTnOf(par)?.getAttribute("grpId")
        if (grp !== null && grp !== undefined && elements(par, "p:spTgt").some((t) => t.getAttribute("spid") === spid))
            used.push(Number(grp))
    }
    return used.filter(Number.isFinite)
}

/**  the build entry of an effect group as XML  */
const buildXml = (spec: EffectSpec, grpId: number): string | null => {
    if (spec.build !== null)
        return spec.build
    const part = spec.target.part
    const spid = `spid="${spec.target.spid}" grpId="${grpId}"`
    if (part?.kind === "chart")
        return `<p:bldGraphic ${spid}><p:bldSub><a:bldChart bld="${part.step === "category" ? "category" : "series"}" `
            + "animBg=\"0\"/></p:bldSub></p:bldGraphic>"
    const bld = spec.ref.template.bld
    if (bld === null)
        return null
    return part?.kind === "para" ? `<p:bldP ${spid} build="p"/>` : `<p:bldP ${spid}${bld === "" ? "" : ` ${bld}`}/>`
}

/**  add a build entry unless the build list has one of its shape and
     group (the list goes before the extensions of the timing)  */
const addBuild = (timing: Element, xml: string): Element | null => {
    const doc = timing.ownerDocument as Document
    const el = doc.importNode(parseXml(`<x xmlns:p="${NS_P}" xmlns:a="${NS_A}">${xml}</x>`).documentElement?.firstChild as Element,
        true) as Element
    let list = childOf(timing, [ "p:bldLst" ])
    if (list === null) {
        list = p(doc, "bldLst")
        timing.insertBefore(list, childOf(timing, [ "p:extLst" ]))
    }
    const key = (b: Element): string => `${b.nodeName}|${b.getAttribute("spid") ?? ""}|${b.getAttribute("grpId") ?? ""}`
    if (childrenOf(list).some((b) => key(b) === key(el)))
        return null
    list.appendChild(el)
    return el
}

/**  give a new subtree's time nodes fresh ids, in document order  */
const number = (node: Element, ids: () => string): void => {
    for (const cTn of [ ...node.nodeName === "p:cTn" ? [ node ] : [], ...elements(node, "p:cTn") ])
        if (cTn.getAttribute("id") === "0")
            cTn.setAttribute("id", ids())
}

/**
 *  Append effects to a sequence of a slide (created when missing): a
 *  `click` effect opens a click group (in the main sequence the first one
 *  starts with the slide when it does not start on a click), `with`
 *  joins the last time group, `after` opens a time group delayed by the
 *  end of the last one -- whether pptc or another program wrote the
 *  groups before. Effects of one group (the same `group` above 0) share a
 *  build group: a fresh one per shape, unless the spec names it.
 *
 *  @param slide - the slide DOM
 *  @param ref - the sequence
 *  @param effects - the effects, each with its effect group number
 *  @returns the elements that name a shape id (targets, build entries, a
 *           new trigger condition), to follow a shape renumbered later
 */
export const appendEffects = (slide: Document, ref: SequenceRef, effects: { spec: EffectSpec, group: number }[]): Element[] => {
    const timing = ensureTiming(slide)
    let next = maxId(timing)
    const ids = (): string => String(++next)
    const isNew = findSequence(timing, ref) === null
    const seq = sequenceFor(timing, ref, ids)
    const seqCTn = cTnOf(seq) as Element
    const list = childOf(seqCTn, [ "p:childTnLst" ]) as Element
    const named: Element[] = isNew && ref.kind === "trigger" ? elements(seq, "p:spTgt") : []
    const groups = new Map<number, number | null>()
    for (const { spec, group } of effects) {
        let click = childrenOf(list, [ "p:par" ]).at(-1) ?? null
        let timeGroup = click === null ? null : childrenOf(childOf(cTnOf(click), [ "p:childTnLst" ]), [ "p:par" ]).at(-1) ?? null
        if (spec.start === "click" || click === null || timeGroup === null) {
            const first = childrenOf(list, [ "p:par" ]).length === 0
            const conds = startAfter(slide, ref.kind === "trigger" && first ? "0" : "indefinite")
            if (ref.kind === "main" && first && spec.start !== "click")
                conds.appendChild(p(slide, "cond", { evt: "onBegin", delay: "0" }, p(slide, "tn", { val: seqCTn.getAttribute("id") ?? "" })))
            click = container(slide, { fill: "hold" }, conds)
            list.appendChild(click)
            number(click, ids)
            timeGroup = null
        }
        if (timeGroup === null || spec.start === "after") {
            const delay = timeGroup === null ? 0 : groupEnd(timeGroup)
            timeGroup = container(slide, { fill: "hold" }, startAfter(slide, String(delay)))
            childOf(cTnOf(click), [ "p:childTnLst" ])?.appendChild(timeGroup)
            number(timeGroup, ids)
        }

        /*  the build group: the spec's, else one per effect group and shape  */
        let grpId: number | null = null
        if (spec.ref.template.grp) {
            if (spec.grpId !== null)
                grpId = spec.grpId
            else if (group > 0 && groups.get(group) !== undefined)
                grpId = groups.get(group) ?? null
            else {
                grpId = Math.max(-1, ...usedGroups(timing, spec.target.spid)) + 1
                if (group > 0)
                    groups.set(group, grpId)
            }
        }
        const cTn = p(slide, "cTn", effectAttrs(spec, grpId), startAfter(slide, String(spec.delay)), ...behaviours(slide, spec))
        const effect = p(slide, "par", {}, cTn)
        childOf(cTnOf(timeGroup), [ "p:childTnLst" ])?.appendChild(effect)
        number(effect, ids)
        named.push(...elements(effect, "p:spTgt"))
        const bld = grpId === null ? null : buildXml(spec, grpId)
        const entry = bld === null ? null : addBuild(timing, bld)
        if (entry !== null)
            named.push(entry)
    }
    return named
}

/**  the colour of a colour element as pptc names it: RRGGBB or a theme
     colour, null for any other form  */
const colorName = (el: Element | null): string | null => {
    if (el === null || childrenOf(el).length > 0)
        return null
    const val = el.getAttribute("val")
    return el.nodeName === "a:srgbClr" || el.nodeName === "a:schemeClr" ? val : null
}

/**  the target of an `p:spTgt`  */
export const targetOf = (tgt: Element): EffectTarget => {
    const spid = tgt.getAttribute("spid") ?? ""
    const sub = childrenOf(tgt)[0]
    if (sub === undefined)
        return { spid, part: null }
    if (sub.nodeName === "p:bg")
        return { spid, part: { kind: "bg" } }
    const pRg = childOf(childOf(tgt, [ "p:txEl" ]), [ "p:pRg" ])
    if (pRg !== null)
        return { spid, part: { kind: "para", st: Number(pRg.getAttribute("st") ?? "0"), end: Number(pRg.getAttribute("end") ?? "0") } }
    const chart = childOf(childOf(tgt, [ "p:graphicEl" ]), [ "a:chart" ])
    if (chart !== null)
        return { spid, part: { kind: "chart", series: Number(chart.getAttribute("seriesIdx") ?? "-1"),
            category: Number(chart.getAttribute("categoryIdx") ?? "-1"), step: chart.getAttribute("bldStep") ?? "allPts" } }
    return { spid, part: null }
}

/**  the build entry of a shape's build group as XML, null when none  */
const buildOf = (timing: Element, spid: string, grpId: string | null): string | null => {
    if (grpId === null)
        return null
    const bld = childrenOf(childOf(timing, [ "p:bldLst" ])).find((b) => b.getAttribute("spid") === spid && b.getAttribute("grpId") === grpId)
    return bld === undefined ? null : serializeBuild(bld)
}

/**  a build entry as XML (prefixes kept, namespace declarations left out)  */
const serializeBuild = (el: Element): string => {
    const attrs = Array.from({ length: el.attributes.length }, (_, i) => el.attributes.item(i))
        .filter((a) => a !== null && !a.name.startsWith("xmlns")).map((a) => ` ${a?.name ?? ""}="${a?.value ?? ""}"`).join("")
    const children = childrenOf(el).map(serializeBuild).join("")
    return children === "" ? `<${el.nodeName}${attrs}/>` : `<${el.nodeName}${attrs}>${children}</${el.nodeName}>`
}

/**  one effect as read  */
const readEffect = (timing: Element, par: Element): ReadEffect => {
    const cTn = cTnOf(par) as Element
    const cls = cTn.getAttribute("presetClass") ?? ""
    const presetId = Number(cTn.getAttribute("presetID") ?? "0")
    const presetSubtype = Number(cTn.getAttribute("presetSubtype") ?? "0")
    const type = cTn.getAttribute("nodeType")
    const start: EffectStart = type === "withEffect" ? "with" : type === "afterEffect" ? "after" : "click"
    const tgt = elements(par, "p:spTgt")[0]
    const target = tgt === undefined ? null : targetOf(tgt)
    const ref = effectOfPreset(cls, presetId, presetSubtype)
    if (ref === null || target === null)
        return { node: par, cls, presetId, presetSubtype, start, target, spec: null }
    const delay = delayOf(cTn)
    const count = cTn.getAttribute("repeatCount")
    const found = amountOf(par)
    const amount = found === null ? null
        : found.kind === "scale" ? (found.el.getAttribute("x") === found.el.getAttribute("y") ? Number(found.el.getAttribute("x")) / 1000 : null)
            : found.kind === "rotate" ? Number(found.el.getAttribute("by")) / 60000
                : Number(fraction((1 - Number(found.el.getAttribute("val"))) * 100))
    const spec: EffectSpec = {
        ref, target, start,
        delay: Number.isFinite(delay) ? delay : 0,
        duration: ref.template.dur > 1 ? effectSpan(par) : null,
        repeat: count,
        autoRev: cTn.getAttribute("autoRev") === "1",
        rewind: cTn.getAttribute("fill") === "remove" && ref.template.attrs.fill !== "remove",
        color: colorName(childrenOf(childOf(elements(par, "p:animClr")[0] ?? null, [ "p:to" ]))[0] ?? null),
        amount: amount !== null && Number.isFinite(amount) ? amount : null,
        path: elements(par, "p:animMotion")[0]?.getAttribute("path") ?? null,
        grpId: cTn.hasAttribute("grpId") ? Number(cTn.getAttribute("grpId")) : null,
        build: buildOf(timing, target.spid, cTn.getAttribute("grpId"))
    }
    const ease = easeOf(cls, cTn)
    if (ease !== undefined)
        spec.ease = ease
    return { node: par, cls, presetId, presetSubtype, start, target, spec }
}

/**  the effects of a sequence in order  */
const sequenceEffects = (timing: Element, seqCTn: Element): ReadEffect[] =>
    childrenOf(childOf(seqCTn, [ "p:childTnLst" ]), [ "p:par" ]).flatMap((click) =>
        childrenOf(childOf(cTnOf(click), [ "p:childTnLst" ]), [ "p:par" ]).flatMap((group) =>
            childrenOf(childOf(cTnOf(group), [ "p:childTnLst" ]), [ "p:par" ]).filter(isEffectPar).map((par) => readEffect(timing, par))))

/**
 *  Read the animations of a slide as flat lists: the main sequence and
 *  the interactive sequences (by trigger shape id), each effect with its
 *  start, target and -- when the catalogue knows its preset -- its spec.
 *
 *  @param slide - the slide DOM
 *  @returns the sequences, empty when the slide has no timing
 */
export const readTiming = (slide: Document): ReadTiming => {
    const timing = timingOf(slide)
    const out: ReadTiming = { main: [], triggers: [] }
    if (timing === null)
        return out
    for (const { cTn, trigger } of sequences(timing))
        if (trigger === null)
            out.main.push(...sequenceEffects(timing, cTn))
        else
            out.triggers.push({ spid: trigger, effects: sequenceEffects(timing, cTn) })
    return out
}
