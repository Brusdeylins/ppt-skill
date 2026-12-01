/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/background: a slide's own background (`p:bg`) between OOXML
**  and the form slide.fill `background` takes -- a solid colour, a
**  picture (cropped to the slide's aspect at a focus, stretched or
**  tiled), a linear or radial gradient; written as PowerPoint writes it
**  (`p:bgPr` with the fill and an empty effect list), removed so the
**  layout's background shows again, and read back for `state`.
*/

import type { Document, Element } from "@xmldom/xmldom"
import type { BackgroundInfo } from "../core/model.js"
import type { PlannedBackground } from "../core/ops/registry.js"
import type { SrcRect } from "./image-size.js"
import { NS_A, NS_P, NS_R, childOf, childrenOf, colorElement, firstElement, relRefs } from "./xml.js"

/**  a new element of a namespace with attributes  */
const make = (doc: Document, ns: string, name: string, attrs: Record<string, string> = {}): Element => {
    const el = doc.createElementNS(ns, name)
    for (const [ key, value ] of Object.entries(attrs))
        el.setAttribute(key, value)
    return el
}

/**  the fill element of a background  */
const fillOf = (doc: Document, bg: Exclude<PlannedBackground, { kind: "layout" }>, rid: string | null, crop: SrcRect | null): Element => {
    if (bg.kind === "color") {
        const fill = make(doc, NS_A, "a:solidFill")
        fill.appendChild(colorElement(doc, bg.color))
        return fill
    }
    if (bg.kind === "gradient") {
        const fill = make(doc, NS_A, "a:gradFill", { flip: "none", rotWithShape: "1" })
        const list = make(doc, NS_A, "a:gsLst")
        for (const stop of bg.stops) {
            const gs = make(doc, NS_A, "a:gs", { pos: String(Math.round(stop.pos * 1000)) })
            gs.appendChild(colorElement(doc, stop.color))
            list.appendChild(gs)
        }
        fill.appendChild(list)
        if (bg.type === "radial") {
            const shade = make(doc, NS_A, "a:path", { path: "circle" })
            shade.appendChild(make(doc, NS_A, "a:fillToRect", { l: "50000", t: "50000", r: "50000", b: "50000" }))
            fill.appendChild(shade)
        }
        else
            fill.appendChild(make(doc, NS_A, "a:lin", { ang: String(Math.round(bg.angle * 60000)), scaled: "0" }))
        fill.appendChild(make(doc, NS_A, "a:tileRect"))
        return fill
    }
    const fill = make(doc, NS_A, "a:blipFill", { dpi: "0", rotWithShape: "1" })
    const blip = make(doc, NS_A, "a:blip")
    blip.setAttributeNS(NS_R, "r:embed", rid ?? "")
    fill.appendChild(blip)
    const srcRect = make(doc, NS_A, "a:srcRect")
    for (const [ side, value ] of Object.entries(crop ?? {}))
        if (value !== 0)
            srcRect.setAttribute(side, String(value))
    fill.appendChild(srcRect)
    if (bg.fit === "tile")
        fill.appendChild(make(doc, NS_A, "a:tile", { tx: "0", ty: "0", sx: "100000", sy: "100000", flip: "none", algn: "tl" }))
    else {
        const stretch = make(doc, NS_A, "a:stretch")
        stretch.appendChild(make(doc, NS_A, "a:fillRect"))
        fill.appendChild(stretch)
    }
    return fill
}

/**
 *  The relationship ids the slide's own background references (a
 *  picture).
 *
 *  @param slide - the slide document
 *  @returns the ids
 */
export const backgroundRefs = (slide: Document): string[] => {
    const bg = firstElement(slide, "p:bg")
    return bg === null ? [] : relRefs(bg).map((r) => r.attr.value)
}

/**
 *  Set a slide's own background: in place of the one it has, or none --
 *  the layout's shows again.
 *
 *  @param slide - the slide document (changed in place)
 *  @param bg - the background
 *  @param rid - the relationship id of a picture background
 *  @param crop - a picture's crop to the slide's aspect, null for none
 */
export const writeBackground = (slide: Document, bg: PlannedBackground, rid: string | null = null, crop: SrcRect | null = null): void => {
    const cSld = firstElement(slide, "p:cSld")
    if (cSld === null)
        return
    for (const old of childrenOf(cSld, [ "p:bg" ]))
        cSld.removeChild(old)
    if (bg.kind === "layout")
        return
    const el = make(slide, NS_P, "p:bg")
    const bgPr = make(slide, NS_P, "p:bgPr")
    bgPr.appendChild(fillOf(slide, bg, rid, crop))
    bgPr.appendChild(make(slide, NS_A, "a:effectLst"))
    el.appendChild(bgPr)
    cSld.insertBefore(el, cSld.firstChild)
}

/**  the percent value of a DrawingML attribute (1/1000 %)  */
const percent = (el: Element | null, attr: string): number => Number(el?.getAttribute(attr) ?? "0") / 1000 || 0

/**
 *  Read a slide's own background in the form slide.fill `background`
 *  takes, colours resolved to RRGGBB.
 *
 *  @param slide - the slide document
 *  @param colorOf - resolves a colour container to RRGGBB
 *  @param imageOf - the media file name of a relationship id
 *  @returns the background, undefined when the slide has none of its own
 */
export const readBackground = (slide: Document, colorOf: (el: Element | null) => string | undefined,
    imageOf: (rid: string) => string | null): BackgroundInfo | undefined => {
    const bg = firstElement(slide, "p:bg")
    if (bg === null || bg.parentNode?.nodeName !== "p:cSld")
        return undefined
    const bgPr = childOf(bg, [ "p:bgPr" ])
    if (bgPr === null)
        return { other: "theme" }
    const fill = childOf(bgPr, [ "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:noFill", "a:grpFill" ])
    if (fill?.nodeName === "a:solidFill") {
        const color = colorOf(fill)
        return color === undefined ? { other: "solidFill" } : { color }
    }
    if (fill?.nodeName === "a:gradFill") {
        const stops = childrenOf(childOf(fill, [ "a:gsLst" ]), [ "a:gs" ]).map((gs) => ({ color: colorOf(gs) ?? "000000",
            pos: Math.round(percent(gs, "pos") * 100) / 100 }))
        const radial = childOf(fill, [ "a:path" ]) !== null
        const angle = Math.round(Number(childOf(fill, [ "a:lin" ])?.getAttribute("ang") ?? "0") / 600) / 100
        return { gradient: { stops, ...radial ? { type: "radial" as const } : angle !== 90 && { angle } } }
    }
    if (fill?.nodeName === "a:blipFill") {
        const rid = childOf(fill, [ "a:blip" ])?.getAttributeNS(NS_R, "embed") ?? ""
        const image = imageOf(rid)
        const tiled = childOf(fill, [ "a:tile" ]) !== null
        const src = childOf(fill, [ "a:srcRect" ])
        const [ l, t, r, b ] = [ "l", "t", "r", "b" ].map((a) => percent(src, a)) as [ number, number, number, number ]
        const cut = l + r > 0 || t + b > 0
        const focus = (a: number, z: number): number => a + z > 0 ? Math.round(a / (a + z) * 100) / 100 : 0.5
        const off = cut && (focus(l, r) !== 0.5 || focus(t, b) !== 0.5)
        return { ...image !== null && { image }, fit: tiled ? "tile" : cut ? "crop" : "stretch",
            ...off && { focus: { x: focus(l, r), y: focus(t, b) } } }
    }
    return { other: fill?.nodeName.slice(2) ?? "none" }
}
