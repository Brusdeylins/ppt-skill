/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/styles: the design styles of free elements -- `card`, `pill`,
**  `glass`, `heading-rule` -- as the plain design fields they stand for
**  (fill, border, shadow, radius), built from the template's theme
**  colours only, so they follow every template (a restyle replaces the
**  shadow too: only `card` casts one); and the deck's default
**  style (custom property `pptcDesignStyle`) for new shapes. Resolved at
**  plan time: the engine only ever sees plain fields.
*/

import { PptcError } from "../infra/errors.js"
import { DESIGN_STYLES, ROUNDED_SHAPES, type DesignStyle, type ElementSpec, type Fill, type Shadow } from "../schema/payloads.js"

/**  the custom document property naming the deck's default style  */
export const DESIGN_STYLE_PROP = "pptcDesignStyle"

/**  the styles a deck default may name (they fit every shape)  */
export const DECK_STYLES = [ "card", "glass", "plain" ] as const

/**  the design fields a style stands for  */
export interface DesignFields {
    fill?: Fill
    border?: Fill
    borderPt?: number
    shadow?: Shadow
    radius?: number | "full"
}

/**  what a style is applied to: a box (textbox, shape), a rounded shape
     (it takes a radius), a line or a connector  */
export type DesignTarget = "box" | "rounded" | "line"

/**  a two-stop gradient from the theme's first to its second accent  */
const accents = (angle: number): Fill => ({ gradient: { stops: [ { color: "accent1" }, { color: "accent2" } ], angle } })

/**  the corner radius of a card in inches  */
const CARD_RADIUS = 0.08

/**
 *  The design fields of a style for an element.
 *
 *  @param style - the style
 *  @param target - what the element is
 *  @param label - the element's name, for errors
 *  @returns the fields the style sets
 */
export const designFields = (style: DesignStyle, target: DesignTarget, label: string): DesignFields => {
    const misfit = (needs: string): never => {
        throw new PptcError("E_SCHEMA", `element '${label}': style '${style}' needs ${needs}`)
    }
    switch (style) {
        case "card":
            if (target === "line")
                misfit("a box (textbox or shape) -- a line takes 'heading-rule'")
            return { fill: accents(45), shadow: "soft", ...target === "rounded" && { radius: CARD_RADIUS } }
        case "pill":
            if (target !== "rounded")
                misfit(`a rounded shape (${ROUNDED_SHAPES.join(", ")})`)
            return { fill: accents(0), radius: "full", shadow: "none" }
        case "glass":
            if (target === "line")
                misfit("a box (textbox or shape) -- a line takes 'heading-rule'")
            return {
                fill: { gradient: { stops: [ { color: "tx1", transparency: 80 }, { color: "tx1", transparency: 95 } ], angle: 90 } },
                border: { gradient: { stops: [ { color: "tx1", transparency: 40 }, { color: "tx1", transparency: 85 } ], angle: 90 } },
                borderPt: 0.75,
                shadow: "none"
            }
        case "heading-rule":
            if (target !== "line")
                misfit("a line or a connector")
            return { border: accents(0), borderPt: 2 }
        case "plain":
            return {}
    }
}

/**  what a new element is to a style, null when it takes none  */
export const designTarget = (spec: ElementSpec): DesignTarget | null => {
    if (spec.type === "connector" || (spec.type === "shape" && spec.shape === "line"))
        return "line"
    if (spec.type === "shape")
        return (ROUNDED_SHAPES as readonly string[]).includes(spec.shape) ? "rounded" : "box"
    return spec.type === "textbox" ? "box" : null
}

/**
 *  Apply a style to a new element: the fields it stands for, where the
 *  element gives none of its own (a connector's `border` is its `color`,
 *  `borderPt` its `widthPt`). The `style` field goes.
 *
 *  @param spec - the element (changed in place)
 *  @param style - the style, its own unless given
 *  @param label - the element's name, for errors
 */
export const applyDesign = (spec: ElementSpec, style: DesignStyle | undefined, label: string): void => {
    const target = designTarget(spec)
    if (target === null || style === undefined)
        return
    const own = spec as Record<string, unknown>
    for (const [ field, value ] of Object.entries(designFields(style, target, label))) {
        /*  a connector's outline is its `color` and `widthPt`  */
        const key = spec.type !== "connector" ? field : field === "border" ? "color" : field === "borderPt" ? "widthPt" : null
        if (key !== null && own[key] === undefined && !(key === "radius" && spec.type !== "shape"))
            own[key] = value
    }
    delete own.style
}

/**
 *  The deck's default style for new shapes: the custom property
 *  `pptcDesignStyle` as the document sets it (`meta.props`) or the deck
 *  has it.
 *
 *  @param planned - the custom properties the document set so far
 *  @param deck - the deck's custom properties
 *  @returns the style, undefined when none is set
 */
export const deckDesignStyle = (planned: Record<string, string> | null, deck: Record<string, string> | undefined):
    DesignStyle | undefined => {
    const value = planned?.[DESIGN_STYLE_PROP] ?? deck?.[DESIGN_STYLE_PROP]
    if (value === undefined || value === "")
        return undefined
    if (!(DECK_STYLES as readonly string[]).includes(value))
        throw new PptcError("E_SCHEMA", `custom property ${DESIGN_STYLE_PROP} is '${value}' -- a deck style is one of `
            + `${DECK_STYLES.join(", ")}`)
    return value as DesignStyle
}

/**  whether a name is a design style (el.set `style` on a textbox, shape
     or connector)  */
export const isDesignStyle = (name: string): name is DesignStyle =>
    (DESIGN_STYLES as readonly string[]).includes(name)
