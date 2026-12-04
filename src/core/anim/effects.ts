/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/anim/effects: the effect catalogue as the ops and the state read
**  it -- an effect by type, name and option (with the valid values when
**  one is unknown), an effect time node's preset back to its name, and
**  what an effect takes beyond its timing (a colour, an amount, a path).
*/

import type { AnimType } from "../../schema/payloads.js"
import { CATALOGUE, TOKENS, type EffectTemplate } from "./catalogue.js"

export type { EffectTemplate }

/**  the OOXML preset class of each animation type  */
export const PRESET_CLASS: Readonly<Record<AnimType, string>> = { entrance: "entr", emphasis: "emph", exit: "exit", path: "path" }

/**  an effect as the catalogue names it  */
export interface EffectRef {
    type: AnimType
    effect: string
    /**  the option, "" for none  */
    dir: string
    template: EffectTemplate
}

/**  the effect names of a type, sorted  */
export const effectNames = (type: AnimType): string[] => Object.keys(CATALOGUE[type]).sort()

/**
 *  The template of an effect option.
 *
 *  @param type - the animation type
 *  @param effect - the effect name
 *  @param dir - the option, undefined for the effect's default
 *  @returns the effect, or a message naming the valid values
 */
export const findEffect = (type: AnimType, effect: string, dir: string | undefined): EffectRef | string => {
    const entry = CATALOGUE[type][effect]
    if (entry === undefined) {
        const other = (Object.keys(CATALOGUE) as AnimType[]).filter((t) => t !== type && CATALOGUE[t][effect] !== undefined)
        return `unknown ${type} effect '${effect}'${other.length > 0 ? ` (it is a ${other.join("/")} effect)` : ""} -- `
            + `valid: ${effectNames(type).join(", ")}`
    }
    const options = Object.keys(entry.options)
    const option = dir ?? entry.default
    const template = entry.options[option]
    if (template === undefined)
        return options.length === 1 && options[0] === "" ? `${type} effect '${effect}' takes no 'dir'`
            : `${type} effect '${effect}' has no dir '${option}' -- valid: ${options.join(", ")}`
    return { type, effect, dir: option, template }
}

/**  the effects by their preset (class, id, subtype), built on first use  */
let byPreset: Map<string, EffectRef> | null = null

/**
 *  The catalogue effect of an effect time node's preset.
 *
 *  @param cls - the preset class (`entr`, `emph`, `exit`, `path`)
 *  @param id - the preset id
 *  @param sub - the preset subtype
 *  @returns the effect, null when the catalogue has none of that preset
 */
export const effectOfPreset = (cls: string, id: number, sub: number): EffectRef | null => {
    if (byPreset === null) {
        byPreset = new Map()
        for (const type of Object.keys(CATALOGUE) as AnimType[])
            for (const [ effect, entry ] of Object.entries(CATALOGUE[type]))
                for (const [ dir, template ] of Object.entries(entry.options))
                    byPreset.set(`${PRESET_CLASS[type]}|${template.id}|${template.sub}`, { type, effect, dir, template })
    }
    return byPreset.get(`${cls}|${id}|${sub}`) ?? null
}

/**
 *  The behaviours of a template as XML (its tokens expanded).
 *
 *  @param template - the template
 *  @returns the XML of the effect time node's children after its start
 *           condition
 */
export const templateBody = (template: EffectTemplate): string =>
    TOKENS.reduce((acc, [ token, text ]) => acc.split(token).join(text), template.body)

/**
 *  The motion path a path effect's template draws of its own (its
 *  `p:animMotion` path) -- what a motion path without a `path` of its
 *  own follows.
 *
 *  @param ref - the effect
 *  @returns the path, null when the template has none
 */
export const templatePath = (ref: EffectRef): string | null =>
    /<p:animMotion [^>]*path="([^"]*)"/.exec(templateBody(ref.template))?.[1] ?? null

/**  the effects that take an amount, and how it applies  */
const AMOUNTS: Readonly<Record<string, "scale" | "rotate" | "opacity">> = {
    "emphasis growShrink": "scale", "emphasis spin": "rotate", "emphasis transparency": "opacity"
}

/**  what an effect takes beyond its timing  */
export interface EffectParams {
    /**  a colour (its one colour animation's target)  */
    color: boolean
    /**  an amount: `scale` (size in percent), `rotate` (degrees),
         `opacity` (transparency in percent); null for none  */
    amount: "scale" | "rotate" | "opacity" | null
    /**  a motion path of its own  */
    path: boolean
    /**  a duration of its own (an effect of one instant or held until the
         slide ends has none)  */
    duration: boolean
}

/**
 *  What an effect takes beyond its timing: a colour when it has exactly
 *  one colour animation with a target colour (changeFillColor,
 *  changeLineColor, changeFontColor), an amount (growShrink, spin,
 *  transparency), a path (a motion path).
 *
 *  @param ref - the effect
 *  @returns the parameters it takes
 */
export const effectParams = (ref: EffectRef): EffectParams => {
    const body = templateBody(ref.template)
    return {
        color: (body.match(/<p:animClr [^>]*>(?:(?!<\/p:animClr>).)*<p:to>/g) ?? []).length === 1,
        amount: AMOUNTS[`${ref.type} ${ref.effect}`] ?? null,
        path: ref.type === "path",
        duration: ref.template.dur > 1
    }
}
