/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/inplace/groups: el.group and el.ungroup on one slide DOM. A new
**  group takes its members where the frontmost one lay, its child space
**  equal to its box (the bounds of the members' turned boxes) -- so every
**  member keeps its transform and its place on the slide. An ungrouped
**  group's children take its place in the stacking order, the group's
**  transform (offset, scale, flips, rotation) baked into each one's own,
**  so none moves on the slide; their ids, and so their glue and
**  animations, stay.
*/

import type { Document, Element } from "@xmldom/xmldom"
import { bakeChild, coverBox, type Xfrm } from "../../core/geometry.js"
import { PptcError } from "../../infra/errors.js"
import { PartAllocator } from "../parts.js"
import { shapeChildren, xfrmElement, xfrmOf } from "../xfrm.js"
import { NS_A, NS_P, childOf } from "../xml.js"

/**  a new element of a namespace with attributes  */
const make = (doc: Document, ns: string, name: string, attrs: Record<string, string> = {}): Element => {
    const el = doc.createElementNS(ns, name)
    for (const [ key, value ] of Object.entries(attrs))
        el.setAttribute(key, value)
    return el
}

/**  an EMU value as an attribute  */
const emu = (v: number): string => String(Math.round(v))

/**
 *  Group elements of one parent (the shape tree or a group) into a new
 *  group of the given name, in their stacking order, where the frontmost
 *  one lay.
 *
 *  @param slide - the slide document
 *  @param members - the elements (each with a transform of its own)
 *  @param name - the group's name
 *  @param taken - shape ids the group must not take beside the slide's
 *                 (ids that left the slide in the apply: their effects
 *                 and the guard's checks still name them)
 *  @returns the new group
 *  @throws PptcError E_SCHEMA when the members lie in different parents
 *          or one has no transform of its own
 */
export const groupShapes = (slide: Document, members: Element[], name: string, taken: Iterable<string> = []): Element => {
    const parent = members[0]?.parentNode as Element | null ?? null
    if (parent === null || members.some((m) => m.parentNode !== parent))
        throw new PptcError("E_SCHEMA", `the elements of group '${name}' do not lie side by side (one group level)`)
    const order = shapeChildren(parent)
    const sorted = [ ...members ].sort((a, b) => order.indexOf(a) - order.indexOf(b))
    const covers = sorted.map((m) => {
        const xf = xfrmOf(m)
        if (xf === null)
            throw new PptcError("E_SCHEMA", `an element of group '${name}' has no frame of its own (it inherits one)`)
        return coverBox(xf)
    })
    const x = Math.min(...covers.map((c) => c.x))
    const y = Math.min(...covers.map((c) => c.y))
    const w = Math.max(...covers.map((c) => c.x + c.w)) - x
    const h = Math.max(...covers.map((c) => c.y + c.h)) - y

    const group = make(slide, NS_P, "p:grpSp")
    const nv = make(slide, NS_P, "p:nvGrpSpPr")
    const id = Math.max(PartAllocator.shapeIds(slide)(), ...[ ...taken ].map((t) => (Number(t) || 0) + 1))
    nv.appendChild(make(slide, NS_P, "p:cNvPr", { id: String(id), name }))
    nv.appendChild(make(slide, NS_P, "p:cNvGrpSpPr"))
    nv.appendChild(make(slide, NS_P, "p:nvPr"))
    group.appendChild(nv)
    const grpSpPr = make(slide, NS_P, "p:grpSpPr")
    const xfrm = make(slide, NS_A, "a:xfrm")
    /*  the child space is the box: the members keep their transforms  */
    xfrm.appendChild(make(slide, NS_A, "a:off", { x: emu(x), y: emu(y) }))
    xfrm.appendChild(make(slide, NS_A, "a:ext", { cx: emu(w), cy: emu(h) }))
    xfrm.appendChild(make(slide, NS_A, "a:chOff", { x: emu(x), y: emu(y) }))
    xfrm.appendChild(make(slide, NS_A, "a:chExt", { cx: emu(w), cy: emu(h) }))
    grpSpPr.appendChild(xfrm)
    group.appendChild(grpSpPr)
    parent.insertBefore(group, sorted[sorted.length - 1] as Element)
    for (const member of sorted)
        group.appendChild(member)
    return group
}

/**  write a transform into an element's own transform element  */
const writeXfrm = (shape: Element, xf: Xfrm): void => {
    const xfrm = xfrmElement(shape)
    if (xfrm === null)
        return
    childOf(xfrm, [ "a:off" ])?.setAttribute("x", emu(xf.x))
    childOf(xfrm, [ "a:off" ])?.setAttribute("y", emu(xf.y))
    childOf(xfrm, [ "a:ext" ])?.setAttribute("cx", emu(xf.w))
    childOf(xfrm, [ "a:ext" ])?.setAttribute("cy", emu(xf.h))
    const rot = Math.round(xf.rot * 60000) % 21600000
    if (rot === 0)
        xfrm.removeAttribute("rot")
    else
        xfrm.setAttribute("rot", String(rot))
    for (const [ attr, on ] of [ [ "flipH", xf.flipH ], [ "flipV", xf.flipV ] ] as const)
        if (on)
            xfrm.setAttribute(attr, "1")
        else
            xfrm.removeAttribute(attr)
}

/**
 *  Ungroup a group: its children take its place in the stacking order,
 *  the group's transform baked into each one's own.
 *
 *  @param group - the group (`p:grpSp`)
 *  @returns the children, in stacking order
 */
export const ungroupShape = (group: Element): Element[] => {
    const parent = group.parentNode as Element
    const g = xfrmOf(group)
    const children = shapeChildren(group)
    for (const child of children) {
        const xf = xfrmOf(child)
        if (g !== null && xf !== null)
            writeXfrm(child, bakeChild(g, xf))
        parent.insertBefore(child, group)
    }
    parent.removeChild(group)
    return children
}
