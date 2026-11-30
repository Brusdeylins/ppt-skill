/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/xfrm: the transforms of a slide's elements as DOM facts -- an
**  element's own `a:xfrm` (a graphic frame's `p:xfrm`, a group's with its
**  child space), the groups it lies in, and the frame it shows on the
**  slide; the plane math is core/geometry's.
*/

import type { Element } from "@xmldom/xmldom"
import { slideFrame, type Chain, type Xfrm } from "../core/geometry.js"
import { childOf } from "./xml.js"

/**  the elements of a shape tree pptc reads: shapes, pictures, graphic
     frames, connectors, groups  */
export const SHAPE_NODES = [ "p:sp", "p:pic", "p:graphicFrame", "p:cxnSp", "p:grpSp" ]

/**  the transform element of a shape: a graphic frame's `p:xfrm`, else
     the `a:xfrm` of its shape properties (a group's `p:grpSpPr`)  */
export const xfrmElement = (shape: Element): Element | null =>
    shape.nodeName === "p:graphicFrame" ? childOf(shape, [ "p:xfrm" ])
        : childOf(childOf(shape, [ "p:spPr", "p:grpSpPr" ]), [ "a:xfrm" ])

/**  whether an OOXML boolean attribute is on  */
const on = (el: Element, attr: string): boolean => [ "1", "true", "on" ].includes(el.getAttribute(attr) ?? "")

/**  the box of an `a:off`/`a:ext` pair (or `a:chOff`/`a:chExt`), null
     when incomplete  */
const boxOf = (xfrm: Element, offName: string, extName: string): { x: number, y: number, w: number, h: number } | null => {
    const off = childOf(xfrm, [ offName ])
    const ext = childOf(xfrm, [ extName ])
    if (off === null || ext === null)
        return null
    const box = { x: Number(off.getAttribute("x")), y: Number(off.getAttribute("y")),
        w: Number(ext.getAttribute("cx")), h: Number(ext.getAttribute("cy")) }
    return Object.values(box).every(Number.isFinite) ? box : null
}

/**
 *  The transform of an element in its parent's coordinates (EMU,
 *  degrees), with a group's child space.
 *
 *  @param shape - the element
 *  @returns the transform, null when the element has none of its own
 */
export const xfrmOf = (shape: Element): Xfrm | null => {
    const xfrm = xfrmElement(shape)
    const box = xfrm === null ? null : boxOf(xfrm, "a:off", "a:ext")
    if (xfrm === null || box === null)
        return null
    const rot = Number(xfrm.getAttribute("rot") ?? "0")
    const ch = shape.nodeName === "p:grpSp" ? boxOf(xfrm, "a:chOff", "a:chExt") : null
    return { ...box, rot: Number.isFinite(rot) ? rot / 60000 : 0, flipH: on(xfrm, "flipH"), flipV: on(xfrm, "flipV"),
        ...(ch !== null && { ch }) }
}

/**  a group's transform; a group without one of its own maps its
     children as they are  */
const groupXfrm = (group: Element): Xfrm =>
    xfrmOf(group) ?? { x: 0, y: 0, w: 0, h: 0, rot: 0, flipH: false, flipV: false }

/**
 *  The groups an element lies in, outermost first.
 *
 *  @param shape - the element
 *  @returns their transforms (empty for a top-level element)
 */
export const chainOf = (shape: Element): Chain => {
    const chain: Chain = []
    for (let up = shape.parentNode as Element | null; up !== null && up.nodeName === "p:grpSp"; up = up.parentNode as Element | null)
        chain.unshift(groupXfrm(up))
    return chain
}

/**
 *  The groups an element lies in, outermost first, as elements.
 *
 *  @param shape - the element
 *  @returns the group elements (empty for a top-level element)
 */
export const groupsOf = (shape: Element): Element[] => {
    const groups: Element[] = []
    for (let up = shape.parentNode as Element | null; up !== null && up.nodeName === "p:grpSp"; up = up.parentNode as Element | null)
        groups.unshift(up)
    return groups
}

/**
 *  The frame an element shows on the slide (EMU, degrees).
 *
 *  @param shape - the element
 *  @param chain - the groups it lies in (default: its ancestors)
 *  @returns the frame, null when the element has no transform of its own
 */
export const slideBoxOf = (shape: Element, chain: Chain = chainOf(shape)): ReturnType<typeof slideFrame> | null => {
    const xf = xfrmOf(shape)
    return xf === null ? null : slideFrame(chain, xf)
}

/**  the group transforms of a group's children: the chain they lie in  */
export const childChain = (chain: Chain, group: Element): Chain => [ ...chain, groupXfrm(group) ]

/**
 *  The direct children of a shape tree or group that are elements.
 *
 *  @param parent - `p:spTree` or `p:grpSp`
 *  @returns its shapes in stacking order
 */
export const shapeChildren = (parent: Element): Element[] => {
    const out: Element[] = []
    for (let n = parent.firstChild; n !== null; n = n.nextSibling)
        if (n.nodeType === 1 && SHAPE_NODES.includes(n.nodeName))
            out.push(n as Element)
    return out
}
