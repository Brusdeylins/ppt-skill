/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/transition: a slide's transition between its OOXML form and
**  pptc's flat form, as PowerPoint writes it (the oracle test holds the
**  writer to every transition PowerPoint wrote for the catalogue). A
**  transition is a `p:transition` -- its speed `spd` (fast 0.5 s, med
**  0.75 s, slow 1 s), its advance (`advClick`, `advTm`), its effect
**  element, a sound -- and, when its effect or its duration needs a newer
**  reader, an `mc:AlternateContent`: the choice requires the effect's
**  namespace (p14, p15, p159 Morph; p14 for a duration `p14:dur` of
**  another length than a speed's) and the fallback carries the same
**  transition without the duration, with an effect older readers know
**  (PowerPoint's fade for the newer ones).
*/

import type { Document, Element } from "@xmldom/xmldom"
import type { TransitionInfo } from "../core/model.js"
import type { PlannedTransition } from "../core/ops/registry.js"
import { findTransition, transitionDuration, transitionOfEffect } from "../core/anim/transitions.js"
import { PptcError } from "../infra/errors.js"
import { NS_A, NS_P, NS_R, childOf, childrenOf, parseXml, relRefs, serializeElement } from "./xml.js"

/**  the markup-compatibility namespace  */
export const NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

/**  the namespaces of the newer effects and of the duration  */
const NS_EXT: Readonly<Record<string, string>> = {
    p14: "http://schemas.microsoft.com/office/powerpoint/2010/main",
    p15: "http://schemas.microsoft.com/office/powerpoint/2012/main",
    p159: "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
}

/**  a transition in pptc's flat form as the writer takes it: the effect
     element ("" for none) and its fallback (null: the same), the duration
     in ms (null: none written), the advance  */
export interface TransitionSpec {
    effect: string
    fallback: string | null
    dur: number | null
    click: boolean
    /**  advance after ms, null: no time  */
    after: number | null
}

/**  the durations PowerPoint writes as a speed alone  */
const SPEEDS: Readonly<Record<number, string>> = { 500: "fast", 750: "med", 1000: "slow" }

/**
 *  Whether an element is an `mc:AlternateContent` holding a transition.
 *
 *  @param el - a child of the slide root
 *  @returns true for a transition's alternate content
 */
export const isTransitionContent = (el: Element): boolean =>
    el.nodeName === "mc:AlternateContent" && childrenOf(el).some((branch) => childrenOf(branch, [ "p:transition" ]).length > 0)

/**
 *  The transition of a slide: its `p:transition`, or the
 *  `mc:AlternateContent` holding it.
 *
 *  @param slide - the slide DOM
 *  @returns the node, null when the slide has none
 */
export const transitionNode = (slide: Document): Element | null => {
    const root = slide.documentElement
    return root === null ? null : childrenOf(root).find((el) => el.nodeName === "p:transition" || isTransitionContent(el)) ?? null
}

/**  the `p:transition` a reader takes: the plain one, or the choice's  */
const activeTransition = (node: Element): Element | null =>
    node.nodeName === "p:transition" ? node : childOf(childOf(node, [ "mc:Choice" ]), [ "p:transition" ])

/**  the effect element of a `p:transition`, null for none  */
const effectOf = (t: Element | null): Element | null =>
    childrenOf(t).find((el) => el.nodeName !== "p:sndAc" && el.nodeName !== "p:extLst") ?? null

/**  an element's XML without namespace declarations  */
const bare = (el: Element | null): string => el === null ? "" : serializeElement(el).replace(/ xmlns:\w+="[^"]*"/g, "")

/**
 *  The XML of a transition as PowerPoint writes it.
 *
 *  @param spec - the transition
 *  @returns the `p:transition` or its `mc:AlternateContent`, "" when there
 *           is nothing to write (no effect, no duration, on click)
 */
export const transitionXml = (spec: TransitionSpec): string => {
    const dur = spec.dur === null || spec.dur <= 0 ? null : Math.round(spec.dur)
    const spd = dur === null || dur <= 500 ? "" : ` spd="${dur <= 750 ? "med" : "slow"}"`
    const p14dur = dur !== null && SPEEDS[dur] === undefined
    const adv = `${spec.click ? "" : " advClick=\"0\""}${spec.after === null ? "" : ` advTm="${Math.round(spec.after)}"`}`
    const prefix = /^<(\w+):/.exec(spec.effect)?.[1] ?? "p"
    const requires = prefix !== "p" ? prefix : p14dur ? "p14" : ""
    const transition = (attrs: string, effect: string): string =>
        `<p:transition${attrs}${effect === "" ? "/>" : `>${effect}</p:transition>`}`
    if (requires === "") {
        const attrs = `${spd}${adv}`
        return attrs === "" && spec.effect === "" ? "" : transition(attrs, spec.effect)
    }
    const dured = p14dur ? `${requires === "p14" ? "" : ` xmlns:p14="${NS_EXT.p14 ?? ""}"`} p14:dur="${dur ?? 0}"` : ""
    return `<mc:AlternateContent xmlns:mc="${NS_MC}"><mc:Choice xmlns:${requires}="${NS_EXT[requires] ?? ""}" Requires="${requires}">`
        + `${transition(`${spd}${dured}${adv}`, spec.effect)}</mc:Choice><mc:Fallback>${transition(`${spd}${adv}`, spec.fallback ?? spec.effect)}`
        + "</mc:Fallback></mc:AlternateContent>"
}

/**  what a transition node holds in pptc's flat form  */
export interface ReadTransitionSpec extends TransitionSpec {
    /**  the effect element's name ("" for none)  */
    element: string
    /**  whether it plays a sound  */
    sound: boolean
    /**  whether it states its duration (`spd` or `p14:dur`)  */
    timed: boolean
}

/**
 *  A transition node in pptc's flat form: the effect of its choice (the
 *  one PowerPoint plays), the duration (`p14:dur`, else its speed), the
 *  advance.
 *
 *  @param node - the `p:transition` or its `mc:AlternateContent`
 *  @returns the flat form, null when the node holds no transition
 */
export const readTransitionSpec = (node: Element): ReadTransitionSpec | null => {
    const t = activeTransition(node)
    if (t === null)
        return null
    const effect = effectOf(t)
    const fallback = node.nodeName === "p:transition" ? null : effectOf(childOf(childOf(node, [ "mc:Fallback" ]), [ "p:transition" ]))
    const dur = t.getAttributeNS(NS_EXT.p14 ?? "", "dur")
    const spd = t.getAttribute("spd")
    const advTm = t.getAttribute("advTm")
    const advClick = t.getAttribute("advClick")
    return {
        effect: bare(effect),
        fallback: fallback === null || bare(fallback) === bare(effect) ? null : bare(fallback),
        dur: dur !== null && dur !== "" && /^\d+$/.test(dur) ? Number(dur) : spd === "slow" ? 1000 : spd === "med" ? 750 : 500,
        click: advClick !== "0" && advClick !== "false",
        after: advTm !== null && /^\d+$/.test(advTm) ? Number(advTm) : null,
        element: effect?.nodeName ?? "",
        sound: childrenOf(t, [ "p:sndAc" ]).length > 0,
        timed: spd !== null || (dur !== null && dur !== "")
    }
}

/**
 *  A slide's transition as `state` shows it, in the form slide.fill
 *  `transition` takes it: the catalogue's name and option, the duration
 *  when not the transition's own, the advance when not on click only.
 *
 *  @param slide - the slide DOM
 *  @returns the transition, null when the slide has none
 */
export const readTransition = (slide: Document): TransitionInfo | null => {
    const node = transitionNode(slide)
    const spec = node === null ? null : readTransitionSpec(node)
    if (spec === null)
        return null
    const ref = transitionOfEffect(spec.effect)
    const type = spec.effect === "" ? "none" : ref?.type ?? "unknown"
    const advance = { ...!spec.click && { click: false as const }, ...spec.after !== null && { after: spec.after / 1000 } }
    const own = type === "none" || type === "unknown" ? null : transitionDuration(type)
    /*  a transition without a duration of its own (cut) written without
        one reads as it was given  */
    const duration = type === "none" || spec.dur === null || spec.dur <= 0 || spec.dur === own || (own === 0 && !spec.timed) ? null
        : spec.dur / 1000
    return {
        type,
        ...ref !== null && ref.dir !== "" && (type === "morph" ? { by: ref.dir as "object" | "word" | "char" } : { dir: ref.dir }),
        ...duration !== null && { duration },
        ...Object.keys(advance).length > 0 && { advance },
        ...spec.sound && { sound: true as const },
        ...type === "unknown" && { effect: spec.element }
    }
}

/**
 *  The flat form of a planned transition.
 *
 *  @param planned - the planned transition
 *  @returns the transition to write
 */
export const plannedSpec = (planned: PlannedTransition): TransitionSpec => {
    if (planned.kind === "none")
        return { effect: "", fallback: null, dur: null, click: true, after: null }
    const ref = findTransition(planned.type, planned.dir)
    if (typeof ref === "string")
        throw new PptcError("E_ENGINE", ref)
    const dur = planned.type === "none" ? null : planned.duration !== null ? Math.round(planned.duration * 1000) : transitionDuration(planned.type)
    return { effect: ref.template.effect, fallback: ref.template.fallback, dur, click: planned.click,
        after: planned.after === null ? null : Math.round(planned.after * 1000) }
}

/**
 *  Set a slide's transition in place of the one it has: written where the
 *  schema puts it (after the colour mapping, before the timing -- also
 *  when the old one lay elsewhere), a sound of the old transition kept
 *  (pptc sets none, it removes none) unless its relationship is dead.
 *
 *  @param slide - the slide DOM
 *  @param planned - the planned transition
 *  @param live - whether a relationship id of the slide resolves
 */
export const writeTransition = (slide: Document, planned: PlannedTransition, live: (rid: string) => boolean = () => true): void => {
    const root = slide.documentElement
    if (root === null)
        return
    const old = transitionNode(slide)
    const sound = old === null ? [] : childrenOf(activeTransition(old), [ "p:sndAc" ])
        .filter((snd) => relRefs(snd).every((ref) => live(ref.attr.value)))
    let xml = transitionXml(plannedSpec(planned))
    if (xml === "" && sound.length > 0)
        xml = "<p:transition/>"
    let node: Element | null = null
    if (xml !== "") {
        const holder = parseXml(`<x xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">${xml}</x>`).documentElement as Element
        node = slide.importNode(childrenOf(holder)[0] as Element, true) as Element
        const targets = node.nodeName === "p:transition" ? [ node ]
            : childrenOf(node).flatMap((branch) => childrenOf(branch, [ "p:transition" ]))
        for (const t of targets)
            for (const snd of sound)
                t.appendChild(snd.cloneNode(true))
    }
    if (old !== null)
        root.removeChild(old)
    if (node === null)
        return
    const after = childOf(root, [ "p:clrMapOvr" ]) ?? childOf(root, [ "p:cSld" ])
    root.insertBefore(node, after?.nextSibling ?? null)
}
