/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/inplace/connectors: glued connectors and groups on one slide
**  DOM -- an el.add connector made a real connector (`p:cxnSp`) glued to
**  its elements (`a:stCxn`/`a:endCxn`: the shape id and the connection
**  site of a side), a glued connector routed between its ends as they
**  lie now (a free end stays where it is), the glue to shapes that left
**  the slide dropped, a group's child moved in slide coordinates and the
**  group's box fitted to its children again.
*/

import type { Document, Element } from "@xmldom/xmldom"
import { inchToEmu, EMU_PER_INCH } from "../../core/model.js"
import { SIDE_DIRS, connectorEnds, dirFromSlide, dirOfShape, dirToSlide, facingSide, fromSlide, gluable, localToParent,
    routeConnector, routeOf, scaleOf, siteAt, siteIndex, toSlide, type Point, type Route, type RouteEnd,
    type Side, type Xfrm } from "../../core/geometry.js"
import type { PlannedEdit } from "../../core/ops/registry.js"
import type { ConnectorSide } from "../../schema/payloads.js"
import { chainOf, xfrmElement, xfrmOf } from "../xfrm.js"
import { NS_A, NS_P, childOf, childrenOf, elements, firstElement } from "../xml.js"

/**  how far an elbow facing the same way at both ends runs beyond them  */
const MARGIN = EMU_PER_INCH / 4

/**  the preset geometry of an element, null when it has none of its own  */
const presetOf = (shape: Element): string | null =>
    childOf(childOf(shape, [ "p:spPr" ]), [ "a:prstGeom" ])?.getAttribute("prst") ?? null

/**  the preset whose sites an element's connection sites are: its own
     when pptc knows its sites, else a rectangle's  */
const sitePreset = (shape: Element): string | null => {
    const preset = presetOf(shape)
    return gluable(preset) ? preset : null
}

/**  the element of a shape id on a slide (the first of an id)  */
const shapeById = (slide: Document, id: string): Element | null => {
    const cNvPr = elements(slide, "p:cNvPr").find((el) => el.getAttribute("id") === id)
    return cNvPr === undefined ? null : cNvPr.parentNode?.parentNode as Element
}

/**  the transform a placeholder without one of its own inherits, null
     for another element  */
export type Inherited = (shape: Element) => Xfrm | null

/**  the transform of an element: its own, else the inherited one  */
const frameOf = (shape: Element, inherited: Inherited): Xfrm | null => xfrmOf(shape) ?? inherited(shape)

/**  the center of an element on the slide, null without a transform  */
const centerOf = (shape: Element, inherited: Inherited): Point | null => {
    const xf = frameOf(shape, inherited)
    return xf === null ? null : toSlide(chainOf(shape), { x: xf.x + xf.w / 2, y: xf.y + xf.h / 2 })
}

/**  the corners of a box  */
const cornersOf = (b: { x: number, y: number, w: number, h: number }): Point[] =>
    [ { x: b.x, y: b.y }, { x: b.x + b.w, y: b.y }, { x: b.x, y: b.y + b.h }, { x: b.x + b.w, y: b.y + b.h } ]

/**  the bounds of points  */
const boundsOf = (points: Point[]): { x: number, y: number, w: number, h: number } => {
    const x = Math.min(...points.map((p) => p.x))
    const y = Math.min(...points.map((p) => p.y))
    return { x, y, w: Math.max(...points.map((p) => p.x)) - x, h: Math.max(...points.map((p) => p.y)) - y }
}

/**  a connection site of an element on the slide: its point, the
     direction it faces and the element's bounds, null when the element
     has no such site  */
const siteOf = (shape: Element, idx: number, inherited: Inherited): RouteEnd | null => {
    const site = siteAt(sitePreset(shape), idx)
    const xf = frameOf(shape, inherited)
    if (site === null || xf === null)
        return null
    const chain = chainOf(shape)
    return { point: toSlide(chain, localToParent(xf, { x: site.x * xf.w, y: site.y * xf.h })),
        dir: dirToSlide(chain, dirOfShape(xf, SIDE_DIRS[site.side])),
        box: boundsOf(cornersOf({ x: 0, y: 0, w: xf.w, h: xf.h }).map((p) => toSlide(chain, localToParent(xf, p)))) }
}

/**  the glue elements of a connector's non-visual properties  */
const GLUE = [ "a:stCxn", "a:endCxn" ] as const

/**
 *  Route a connector anew between its ends: a glued end at its site as
 *  the element lies now, a free end where it is; its path (straight,
 *  elbow, curved) stays.
 *
 *  @param slide - the slide DOM
 *  @param cxn - the connector (`p:cxnSp`)
 *  @param inherited - the frame a placeholder without one inherits
 */
export const routeGlued = (slide: Document, cxn: Element, inherited: Inherited): void => {
    const xf = xfrmOf(cxn)
    if (xf === null)
        return
    const chain = chainOf(cxn)
    const now = connectorEnds(xf)
    const current = [ toSlide(chain, now.from), toSlide(chain, now.to) ]
    const props = firstElement(cxn, "p:cNvCxnSpPr")
    const [ from, to ] = GLUE.map((tag, i): RouteEnd => {
        const glue = childOf(props, [ tag ])
        const end = glue === null ? null : shapeById(slide, glue.getAttribute("id") ?? "")
        const site = end === null || end === cxn ? null : siteOf(end, Number(glue?.getAttribute("idx") ?? "0"), inherited)
        return site ?? { point: current[i] as Point, dir: null }
    }) as [ RouteEnd, RouteEnd ]
    writeRoute(cxn, routeOf(presetOf(cxn)) ?? "straight", from, to)
}

/**  write a connector's geometry between two ends given on the slide,
     in the coordinates of the group it lies in  */
const writeRoute = (cxn: Element, route: Route, from: RouteEnd, to: RouteEnd): void => {
    const chain = chainOf(cxn)
    const local = (end: RouteEnd): RouteEnd => ({ point: fromSlide(chain, end.point),
        dir: end.dir === null ? null : dirFromSlide(chain, end.dir),
        ...end.box !== undefined && { box: boundsOf(cornersOf(end.box).map((p) => fromSlide(chain, p))) } })
    const o = fromSlide(chain, { x: 0, y: 0 })
    const m = fromSlide(chain, { x: MARGIN, y: 0 })
    const geo = routeConnector(route, local(from), local(to), Math.hypot(m.x - o.x, m.y - o.y))
    const doc = cxn.ownerDocument as Document
    const xfrm = xfrmElement(cxn)
    if (xfrm === null)
        return
    for (const attr of [ "rot", "flipH", "flipV" ])
        xfrm.removeAttribute(attr)
    if (geo.rot !== 0)
        xfrm.setAttribute("rot", String(geo.rot * 60000))
    if (geo.flipH)
        xfrm.setAttribute("flipH", "1")
    if (geo.flipV)
        xfrm.setAttribute("flipV", "1")
    const off = childOf(xfrm, [ "a:off" ])
    const ext = childOf(xfrm, [ "a:ext" ])
    off?.setAttribute("x", String(Math.round(geo.x)))
    off?.setAttribute("y", String(Math.round(geo.y)))
    ext?.setAttribute("cx", String(Math.round(geo.w)))
    ext?.setAttribute("cy", String(Math.round(geo.h)))
    const spPr = childOf(cxn, [ "p:spPr" ])
    const old = childrenOf(spPr, [ "a:prstGeom", "a:custGeom" ])[0] ?? null
    const prstGeom = doc.createElementNS(NS_A, "a:prstGeom")
    prstGeom.setAttribute("prst", geo.prst)
    const avLst = doc.createElementNS(NS_A, "a:avLst")
    geo.adj.forEach((val, i) => {
        const gd = doc.createElementNS(NS_A, "a:gd")
        gd.setAttribute("name", `adj${i + 1}`)
        gd.setAttribute("fmla", `val ${val}`)
        avLst.appendChild(gd)
    })
    prstGeom.appendChild(avLst)
    if (old !== null)
        spPr?.replaceChild(prstGeom, old)
    else
        spPr?.insertBefore(prstGeom, xfrm.nextSibling)
}

/**
 *  Make a generated line (`p:sp`, PptxGenJS' connector) a real connector
 *  (`p:cxnSp`): its name, outline and style stay, its empty text body
 *  goes.
 *
 *  @param sp - the generated line
 *  @returns the connector, in the line's place
 */
export const makeConnector = (sp: Element): Element => {
    const doc = sp.ownerDocument as Document
    const cxn = doc.createElementNS(NS_P, "p:cxnSp")
    const nv = doc.createElementNS(NS_P, "p:nvCxnSpPr")
    const nvSpPr = childOf(sp, [ "p:nvSpPr" ])
    const cNvPr = childOf(nvSpPr, [ "p:cNvPr" ])
    const nvPr = childOf(nvSpPr, [ "p:nvPr" ])
    if (cNvPr !== null)
        nv.appendChild(cNvPr)
    nv.appendChild(doc.createElementNS(NS_P, "p:cNvCxnSpPr"))
    nv.appendChild(nvPr ?? doc.createElementNS(NS_P, "p:nvPr"))
    cxn.appendChild(nv)
    for (const part of childrenOf(sp, [ "p:spPr", "p:style", "p:extLst" ]))
        cxn.appendChild(part)
    sp.parentNode?.replaceChild(cxn, sp)
    return cxn
}

/**  one glued end of a new connector: its element and side  */
export interface GlueEnd {
    shape: Element
    side: ConnectorSide
}

/**
 *  Glue a new connector to its elements and route it: an `auto` side is
 *  the one facing the other end (its element's center, or the free end).
 *
 *  @param slide - the slide DOM
 *  @param cxn - the connector (`p:cxnSp`)
 *  @param ends - its glued ends
 *  @param inherited - the frame a placeholder without one inherits
 */
export const glueConnector = (slide: Document, cxn: Element, ends: { from?: GlueEnd, to?: GlueEnd }, inherited: Inherited): void => {
    const xf = xfrmOf(cxn)
    const now = xf === null ? null : connectorEnds(xf)
    const props = firstElement(cxn, "p:cNvCxnSpPr")
    const at = (end: GlueEnd | undefined, free: Point | undefined): Point | null =>
        end !== undefined ? centerOf(end.shape, inherited) : free ?? null
    const points = [ at(ends.from, now?.from), at(ends.to, now?.to) ]
    GLUE.forEach((tag, i) => {
        const end = i === 0 ? ends.from : ends.to
        const self = points[i]
        const other = points[1 - i]
        if (end === undefined || props === null)
            return
        const side: Side = end.side !== "auto" ? end.side
            : self !== null && self !== undefined && other !== null && other !== undefined ? facingSide(self, other) : "right"
        const glue = (cxn.ownerDocument as Document).createElementNS(NS_A, tag)
        glue.setAttribute("id", firstElement(end.shape, "p:cNvPr")?.getAttribute("id") ?? "")
        glue.setAttribute("idx", String(siteIndex(sitePreset(end.shape), side) ?? 0))
        for (const old of childrenOf(props, [ tag ]))
            props.removeChild(old)
        props.insertBefore(glue, i === 0 ? childOf(props, [ "a:endCxn", "a:extLst" ]) : childOf(props, [ "a:extLst" ]))
    })
    routeGlued(slide, cxn, inherited)
}

/**
 *  Drop the glue of the slide's connectors to shapes that left it: the
 *  connectors keep their place.
 *
 *  @param slide - the slide DOM
 *  @param ids - the shape ids that left
 */
export const dropGlue = (slide: Document, ids: Iterable<string>): void => {
    const gone = new Set(ids)
    if (gone.size === 0)
        return
    for (const props of elements(slide, "p:cNvCxnSpPr"))
        for (const glue of childrenOf(props, GLUE))
            if (gone.has(glue.getAttribute("id") ?? ""))
                props.removeChild(glue)
}

/**
 *  An el.set frame (slide coordinates, inches) of a group's child in its
 *  group's child space: each key on its own (the planner lets only
 *  children of groups neither rotated nor mirrored take a frame).
 *
 *  @param shape - the child
 *  @param frame - the frame patch on the slide
 *  @returns the frame patch in the child space, in inches
 */
export const childFramePatch = (shape: Element, frame: NonNullable<PlannedEdit["set"]["frame"]>):
    NonNullable<PlannedEdit["set"]["frame"]> => {
    const out = { ...frame }
    for (const g of chainOf(shape)) {
        const s = scaleOf(g)
        const ch = g.ch ?? g
        if (out.x !== undefined)
            out.x = (ch.x + (inchToEmu(out.x) - g.x) / s.x) / EMU_PER_INCH
        if (out.y !== undefined)
            out.y = (ch.y + (inchToEmu(out.y) - g.y) / s.y) / EMU_PER_INCH
        if (out.w !== undefined)
            out.w = out.w / s.x
        if (out.h !== undefined)
            out.h = out.h / s.y
    }
    return out
}

/**  the box an element covers in its parent's coordinates (its turned
     box's bounds)  */
const coverOf = (shape: Element): { x0: number, y0: number, x1: number, y1: number } | null => {
    const xf = xfrmOf(shape)
    if (xf === null)
        return null
    const corners = [ { x: 0, y: 0 }, { x: xf.w, y: 0 }, { x: 0, y: xf.h }, { x: xf.w, y: xf.h } ].map((p) => localToParent(xf, p))
    return { x0: Math.min(...corners.map((p) => p.x)), y0: Math.min(...corners.map((p) => p.y)),
        x1: Math.max(...corners.map((p) => p.x)), y1: Math.max(...corners.map((p) => p.y)) }
}

/**
 *  Fit the boxes of the groups a changed element lies in to their
 *  children again (as PowerPoint does): a group neither rotated nor
 *  mirrored takes its children's bounds, its scale kept, so no child
 *  moves on the slide.
 *
 *  @param group - the innermost group (`p:grpSp`) of the change
 */
export const refitGroups = (group: Element | null): void => {
    for (let g = group; g !== null && g.nodeName === "p:grpSp"; g = g.parentNode as Element | null) {
        const xf = xfrmOf(g)
        const xfrm = xfrmElement(g)
        if (xf === null || xfrm === null || xf.ch === undefined || xf.rot !== 0 || xf.flipH || xf.flipV)
            return
        const covers = childrenOf(g).filter((c) => c.nodeName !== "p:nvGrpSpPr" && c.nodeName !== "p:grpSpPr")
            .map(coverOf).filter((c): c is NonNullable<ReturnType<typeof coverOf>> => c !== null)
        if (covers.length === 0)
            return
        const s = scaleOf(xf)
        const ch = { x: Math.min(...covers.map((c) => c.x0)), y: Math.min(...covers.map((c) => c.y0)) }
        const chW = Math.max(...covers.map((c) => c.x1)) - ch.x
        const chH = Math.max(...covers.map((c) => c.y1)) - ch.y
        const set = (name: string, a: string, b: string, va: number, vb: number): void => {
            const el = childOf(xfrm, [ name ])
            el?.setAttribute(a, String(Math.round(va)))
            el?.setAttribute(b, String(Math.round(vb)))
        }
        set("a:off", "x", "y", xf.x + (ch.x - xf.ch.x) * s.x, xf.y + (ch.y - xf.ch.y) * s.y)
        set("a:ext", "cx", "cy", chW * s.x, chH * s.y)
        set("a:chOff", "x", "y", ch.x, ch.y)
        set("a:chExt", "cx", "cy", chW, chH)
    }
}

export { routeOf }

/**  the placeholder of a type and idx in a layout or master  */
const placeholderIn = (doc: Document | null, type: string, idx: string | null): Element | null => {
    const sps = doc === null ? [] : elements(doc, "p:sp")
    const phOf = (sp: Element): Element | null => firstElement(sp, "p:ph")
    return sps.find((sp) => idx !== null && phOf(sp)?.getAttribute("idx") === idx)
        ?? sps.find((sp) => phOf(sp) !== null && (phOf(sp)?.getAttribute("type") ?? "body") === type) ?? null
}

/**
 *  The transform a slide placeholder without one of its own inherits:
 *  its layout placeholder's (by idx, else by type), else the master's of
 *  its type.
 *
 *  @param layout - the slide's layout DOM
 *  @param master - the layout's master DOM
 *  @returns the resolver
 */
export const inheritedXfrm = (layout: Document | null, master: Document | null): Inherited => (shape) => {
    const ph = firstElement(shape, "p:ph")
    if (ph === null)
        return null
    const type = ph.getAttribute("type") ?? "body"
    const typed = type === "ctrTitle" ? "title" : type === "subTitle" || type === "obj" ? "body" : type
    const own = placeholderIn(layout, type, ph.getAttribute("idx"))
    const xf = own === null ? null : xfrmOf(own)
    return xf ?? (() => {
        const base = placeholderIn(master, typed, null)
        return base === null ? null : xfrmOf(base)
    })()
}
