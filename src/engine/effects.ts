/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/effects: the DrawingML of the design fields -- a fill or line
**  as a solid colour or a gradient (`a:gradFill`, per-stop transparency),
**  a soft shadow (`a:outerShdw`) and a glow (`a:glow`) in the effect list,
**  the corner radius of a rounded shape (`a:prstGeom` adjust value) --
**  written as PowerPoint writes them, in schema order, for new elements
**  (el.add, after PptxGenJS) and existing ones (el.set) alike.
*/

import type { Document, Element } from "@xmldom/xmldom"
import type { GlowInfo, GradientInfo, ShadowInfo } from "../core/model.js"
import { gradientStops, type Fill, type Glow, type Gradient, type Shadow } from "../schema/payloads.js"
import { NS_A, childrenOf, colorElement } from "./xml.js"

/**  EMU per point  */
const EMU_PER_PT = 12700

/**  DrawingML fill elements (one of them per fill slot)  */
export const FILLS = [ "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill" ]

/**  the children of `p:spPr` that follow its fill (schema order)  */
const SPPR_AFTER_FILL = [ "a:ln", "a:effectLst", "a:effectDag", "a:scene3d", "a:sp3d", "a:extLst" ]

/**  the children of `a:ln` that follow its fill (schema order)  */
const LN_AFTER_FILL = [ "a:prstDash", "a:custDash", "a:round", "a:bevel", "a:miter", "a:headEnd", "a:tailEnd", "a:extLst" ]

/**  the children of `p:spPr` that follow its effects (schema order)  */
const SPPR_AFTER_EFFECTS = [ "a:scene3d", "a:sp3d", "a:extLst" ]

/**  the effects of an effect list in schema order  */
const EFFECT_ORDER = [ "a:blur", "a:fillOverlay", "a:glow", "a:innerShdw", "a:outerShdw", "a:prstShdw", "a:reflection", "a:softEdge" ]

/**  the shadow of `shadow: "soft"`, and what a shadow of its own does
     not give: 6 pt blur, 3 pt away down right, the theme's dark colour  */
export const SOFT_SHADOW = { blurPt: 6, distPt: 3, angle: 45, color: "dk1", transparency: 60 } as const

/**  what a glow does not give: the theme's first accent, 8 pt  */
export const GLOW = { color: "accent1", sizePt: 8, transparency: 60 } as const

/**  the corner adjust value of each rounded preset (`a:gd@name`)  */
const RADIUS_ADJ: Record<string, string> = { roundRect: "adj", round1Rect: "adj", round2SameRect: "adj1", snip1Rect: "adj" }

/**  the other adjust values a preset needs beside its corner's, at their
     defaults: PowerPoint repairs a `round2SameRect` that gives `adj1`
     without `adj2`  */
const RADIUS_COMPANIONS: Record<string, [ string, string ][]> = { round2SameRect: [ [ "adj2", "val 0" ] ] }

/**  a new DrawingML element with attributes  */
const make = (doc: Document, name: string, attrs: Record<string, string> = {}): Element => {
    const el = doc.createElementNS(NS_A, name)
    for (const [ key, value ] of Object.entries(attrs))
        el.setAttribute(key, value)
    return el
}

/**  a colour element with its transparency (`a:alpha`, none when opaque)  */
const colorWithAlpha = (doc: Document, color: string, transparency: number | undefined): Element => {
    const el = colorElement(doc, color)
    if (transparency !== undefined && transparency > 0)
        el.appendChild(make(doc, "a:alpha", { val: String(Math.round((100 - transparency) * 1000)) }))
    return el
}

/**
 *  The `a:gradFill` of a gradient: its stops at their positions with
 *  their transparency, linear at its angle (default 90: top to bottom)
 *  or radial from the centre.
 *
 *  @param doc - the document
 *  @param gradient - the gradient
 *  @returns the fill element
 */
export const gradientFill = (doc: Document, gradient: Gradient): Element => {
    const fill = make(doc, "a:gradFill", { flip: "none", rotWithShape: "1" })
    const list = make(doc, "a:gsLst")
    for (const stop of gradientStops(gradient.stops)) {
        const gs = make(doc, "a:gs", { pos: String(Math.round(stop.pos * 1000)) })
        gs.appendChild(colorWithAlpha(doc, stop.color, stop.transparency))
        list.appendChild(gs)
    }
    fill.appendChild(list)
    if (gradient.type === "radial") {
        const shade = make(doc, "a:path", { path: "circle" })
        shade.appendChild(make(doc, "a:fillToRect", { l: "50000", t: "50000", r: "50000", b: "50000" }))
        fill.appendChild(shade)
    }
    else
        fill.appendChild(make(doc, "a:lin", { ang: String(Math.round((gradient.angle ?? 90) * 60000)), scaled: "0" }))
    fill.appendChild(make(doc, "a:tileRect"))
    return fill
}

/**
 *  The fill element of a fill: a solid colour (with its transparency)
 *  or a gradient.
 *
 *  @param doc - the document
 *  @param fill - the fill
 *  @param transparency - a solid fill's transparency in percent
 *  @returns the fill element
 */
export const fillElement = (doc: Document, fill: Fill, transparency?: number): Element => {
    if (typeof fill !== "string")
        return gradientFill(doc, fill.gradient)
    const solid = make(doc, "a:solidFill")
    solid.appendChild(colorWithAlpha(doc, fill, transparency))
    return solid
}

/**  replace the fill of a property element (`p:spPr`, `a:ln`) by another,
     before the first of its followers  */
const replaceFill = (props: Element, fill: Element, followers: string[]): void => {
    for (const old of childrenOf(props, FILLS))
        props.removeChild(old)
    props.insertBefore(fill, childrenOf(props, followers)[0] ?? null)
}

/**
 *  Set the fill of shape properties (`p:spPr`).
 *
 *  @param spPr - the shape properties
 *  @param fill - a solid colour or a gradient
 *  @param transparency - a solid fill's transparency in percent
 */
export const setShapeFill = (spPr: Element, fill: Fill, transparency?: number): void => {
    replaceFill(spPr, fillElement(spPr.ownerDocument as Document, fill, transparency), SPPR_AFTER_FILL)
}

/**
 *  Set the colour of an outline (`a:ln`): solid or a gradient along it.
 *
 *  @param ln - the outline
 *  @param fill - a solid colour or a gradient
 */
export const setLineFill = (ln: Element, fill: Fill): void => {
    replaceFill(ln, fillElement(ln.ownerDocument as Document, fill), LN_AFTER_FILL)
}

/**
 *  Set the shadow and glow of shape properties in their effect list
 *  (created in schema order; an effect DAG is replaced by it). `none`
 *  removes one -- the list stays, empty, so no theme effect shows
 *  either.
 *
 *  @param spPr - the shape properties
 *  @param shadow - the shadow, undefined to keep the element's
 *  @param glow - the glow, undefined to keep the element's
 */
export const setEffects = (spPr: Element, shadow: Shadow | undefined, glow: Glow | undefined): void => {
    const doc = spPr.ownerDocument as Document
    for (const dag of childrenOf(spPr, [ "a:effectDag" ]))
        spPr.removeChild(dag)
    let list = childrenOf(spPr, [ "a:effectLst" ])[0]
    if (list === undefined) {
        list = make(doc, "a:effectLst")
        spPr.insertBefore(list, childrenOf(spPr, SPPR_AFTER_EFFECTS)[0] ?? null)
    }
    const put = (effect: Element): void => {
        const rank = EFFECT_ORDER.indexOf(effect.nodeName)
        list.insertBefore(effect, childrenOf(list, EFFECT_ORDER.slice(rank + 1))[0] ?? null)
    }
    if (glow !== undefined) {
        for (const old of childrenOf(list, [ "a:glow" ]))
            list.removeChild(old)
        if (glow !== "none") {
            const el = make(doc, "a:glow", { rad: String(Math.round((glow.sizePt ?? GLOW.sizePt) * EMU_PER_PT)) })
            el.appendChild(colorWithAlpha(doc, glow.color ?? GLOW.color, glow.transparency ?? GLOW.transparency))
            put(el)
        }
    }
    if (shadow !== undefined) {
        for (const old of childrenOf(list, [ "a:outerShdw", "a:prstShdw" ]))
            list.removeChild(old)
        if (shadow !== "none") {
            const own = shadow === "soft" ? {} : shadow
            const s = { blurPt: own.blurPt ?? SOFT_SHADOW.blurPt, distPt: own.distPt ?? SOFT_SHADOW.distPt,
                angle: own.angle ?? SOFT_SHADOW.angle, color: own.color ?? SOFT_SHADOW.color,
                transparency: own.transparency ?? SOFT_SHADOW.transparency }
            const el = make(doc, "a:outerShdw", {
                blurRad: String(Math.round(s.blurPt * EMU_PER_PT)),
                dist: String(Math.round(s.distPt * EMU_PER_PT)),
                dir: String(Math.round(s.angle * 60000)),
                algn: "tl",
                rotWithShape: "0"
            })
            el.appendChild(colorWithAlpha(doc, s.color, s.transparency))
            put(el)
        }
    }
}

/**
 *  Set the corner radius of a rounded preset shape: its adjust value
 *  from the radius and the shorter side of its box (PowerPoint keeps the
 *  ratio when the shape is resized later).
 *
 *  @param spPr - the shape properties (with its `a:prstGeom`)
 *  @param radius - the radius in inches, or `full`
 *  @param shortSide - the shorter side of the shape in EMU
 *  @returns false when the shape has no rounded preset
 */
export const setRadius = (spPr: Element, radius: number | "full", shortSide: number): boolean => {
    const geom = childrenOf(spPr, [ "a:prstGeom" ])[0]
    const adj = RADIUS_ADJ[geom?.getAttribute("prst") ?? ""]
    if (geom === undefined || adj === undefined)
        return false
    const doc = spPr.ownerDocument as Document
    let list = childrenOf(geom, [ "a:avLst" ])[0]
    if (list === undefined) {
        list = make(doc, "a:avLst")
        geom.appendChild(list)
    }
    const val = radius === "full" || shortSide <= 0 ? 50000
        : Math.min(50000, Math.round(radius * 914400 / shortSide * 100000))
    const gds = childrenOf(list, [ "a:gd" ])
    const gd = gds.find((g) => g.getAttribute("name") === adj)
        ?? list.insertBefore(make(doc, "a:gd", { name: adj }), gds[0] ?? null) as Element
    gd.setAttribute("fmla", `val ${val}`)
    for (const [ name, fmla ] of RADIUS_COMPANIONS[geom.getAttribute("prst") ?? ""] ?? [])
        if (!gds.some((g) => g.getAttribute("name") === name))
            list.appendChild(make(doc, "a:gd", { name, fmla }))
    return true
}

/**
 *  The radius of a rounded preset shape in inches (two decimals), read
 *  back from its adjust value -- `full` at the half of its shorter side;
 *  null without a rounded preset or an adjust value of its own.
 *
 *  @param spPr - the shape properties
 *  @param shortSide - the shorter side of the shape in EMU
 *  @returns the radius, null when none is set
 */
export const radiusOf = (spPr: Element | null, shortSide: number): number | "full" | null => {
    const geom = childrenOf(spPr, [ "a:prstGeom" ])[0] ?? null
    const adj = RADIUS_ADJ[geom?.getAttribute("prst") ?? ""]
    const gd = childrenOf(childrenOf(geom, [ "a:avLst" ])[0] ?? null, [ "a:gd" ]).find((g) => g.getAttribute("name") === adj)
    const val = /^val (-?\d+)$/.exec(gd?.getAttribute("fmla") ?? "")
    if (adj === undefined || val === null)
        return null
    const v = Number(val[1])
    return v >= 50000 ? "full" : Math.round(v / 100000 * shortSide / 914400 * 100) / 100
}

/**  the transparency in percent of a colour element's `a:alpha`,
     undefined when it is opaque  */
export const alphaTransparency = (color: Element | null): number | undefined => {
    const alpha = Number(childrenOf(color, [ "a:alpha" ])[0]?.getAttribute("val") ?? NaN)
    return Number.isFinite(alpha) && alpha < 100000 ? Math.round((100000 - alpha) / 10) / 100 : undefined
}

/**  DrawingML color elements (one of them per color)  */
const COLORS = [ "a:scrgbClr", "a:srgbClr", "a:hslClr", "a:sysClr", "a:schemeClr", "a:prstClr" ]

/**
 *  Read a gradient fill back in the form el.add and slide.fill take it.
 *
 *  @param fill - the `a:gradFill`
 *  @param colorOf - resolves a colour container to the colour reported
 *  @returns the gradient
 */
export const readGradient = (fill: Element, colorOf: (el: Element | null) => string | undefined): GradientInfo => {
    const stops = childrenOf(childrenOf(fill, [ "a:gsLst" ])[0] ?? null, [ "a:gs" ]).map((gs) => {
        const transparency = alphaTransparency(childrenOf(gs, COLORS)[0] ?? null)
        return { color: colorOf(gs) ?? "000000", pos: Math.round(Number(gs.getAttribute("pos") ?? "0") / 10) / 100,
            ...transparency !== undefined && { transparency } }
    })
    const radial = childrenOf(fill, [ "a:path" ]).length > 0
    const angle = Math.round(Number(childrenOf(fill, [ "a:lin" ])[0]?.getAttribute("ang") ?? "0") / 600) / 100
    return { stops, ...radial ? { type: "radial" as const } : angle !== 90 && { angle } }
}

/**
 *  Read the shadow and glow of shape properties back (their effect
 *  list's `a:outerShdw` and `a:glow`).
 *
 *  @param spPr - the shape properties
 *  @param colorOf - resolves a colour container to the colour reported
 *  @returns the shadow and glow found
 */
export const readEffects = (spPr: Element | null, colorOf: (el: Element | null) => string | undefined):
    { shadow?: ShadowInfo, glow?: GlowInfo } => {
    const list = childrenOf(spPr, [ "a:effectLst" ])[0] ?? null
    const pt = (el: Element, attr: string): number => Math.round(Number(el.getAttribute(attr) ?? "0") / EMU_PER_PT * 100) / 100
    const shdw = childrenOf(list, [ "a:outerShdw" ])[0]
    const glow = childrenOf(list, [ "a:glow" ])[0]
    const out: { shadow?: ShadowInfo, glow?: GlowInfo } = {}
    if (shdw !== undefined) {
        const transparency = alphaTransparency(childrenOf(shdw, COLORS)[0] ?? null)
        out.shadow = { blurPt: pt(shdw, "blurRad"), distPt: pt(shdw, "dist"),
            angle: Math.round(Number(shdw.getAttribute("dir") ?? "0") / 600) / 100, color: colorOf(shdw) ?? "000000",
            ...transparency !== undefined && { transparency } }
    }
    if (glow !== undefined) {
        const transparency = alphaTransparency(childrenOf(glow, COLORS)[0] ?? null)
        out.glow = { color: colorOf(glow) ?? "000000", sizePt: pt(glow, "rad"), ...transparency !== undefined && { transparency } }
    }
    return out
}
