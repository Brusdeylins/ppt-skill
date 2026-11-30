/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/anim/transitions: the transition catalogue as the ops and the
**  state read it -- a transition by name and option (with the valid values
**  when one is unknown), and an effect element back to its name.
*/

import { TRANSITIONS, type TransitionTemplate } from "./transition-catalogue.js"

export type { TransitionTemplate }

/**  a transition as the catalogue names it  */
export interface TransitionRef {
    type: string
    /**  the option, "" for none  */
    dir: string
    template: TransitionTemplate
}

/**  the transition names, sorted  */
export const transitionNames = (): string[] => Object.keys(TRANSITIONS).sort()

/**
 *  The template of a transition option.
 *
 *  @param type - the transition name
 *  @param dir - the option, undefined for the transition's default
 *  @returns the transition, or a message naming the valid values
 */
export const findTransition = (type: string, dir: string | undefined): TransitionRef | string => {
    const entry = TRANSITIONS[type]
    if (entry === undefined)
        return `unknown transition '${type}' -- valid: ${transitionNames().join(", ")}`
    const options = Object.keys(entry.options)
    const option = dir ?? entry.default
    const template = entry.options[option]
    if (template === undefined)
        return options.length === 1 && options[0] === "" ? `transition '${type}' takes no ${type === "morph" ? "'by'" : "'dir'"}`
            : `transition '${type}' has no ${type === "morph" ? "by" : "dir"} '${option}' -- valid: ${options.join(", ")}`
    return { type, dir: option, template }
}

/**
 *  The default duration of a transition (PowerPoint's menu).
 *
 *  @param type - the transition name
 *  @returns milliseconds, 0 for none or an unknown transition
 */
export const transitionDuration = (type: string): number => TRANSITIONS[type]?.dur ?? 0

/**  the transitions by their effect element, built on first use  */
let byEffect: Map<string, TransitionRef> | null = null

/**
 *  The catalogue transition of an effect element.
 *
 *  @param effect - the effect element's XML (namespace declarations left
 *                  out, attributes in any order)
 *  @returns the transition, null when the catalogue has none of it
 */
export const transitionOfEffect = (effect: string): TransitionRef | null => {
    if (byEffect === null) {
        byEffect = new Map()
        for (const [ type, entry ] of Object.entries(TRANSITIONS))
            for (const [ dir, template ] of Object.entries(entry.options))
                byEffect.set(effectKey(template.effect), { type, dir, template })
    }
    return byEffect.get(effectKey(effect)) ?? null
}

/**  an effect element in a canonical form: its name and its attributes
     sorted  */
export const effectKey = (effect: string): string => {
    const m = /^<([\w:]+)((?:\s+[\w:]+="[^"]*")*)\s*\/?>/.exec(effect)
    if (m === null)
        return effect
    const attrs = [ ...(m[2] ?? "").matchAll(/([\w:]+)="([^"]*)"/g) ].filter((a) => !(a[1] ?? "").startsWith("xmlns"))
        .map((a) => `${a[1] ?? ""}=${a[2] ?? ""}`).sort()
    return [ m[1], ...attrs ].join(" ")
}
