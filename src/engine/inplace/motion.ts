/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/inplace/motion: the paths of anim.explain's moves, drawn from
**  the slide as it lies when the move's step replays. A motion path is an
**  offset from the element's place on the slide, in fractions of the
**  slide's width and height (PowerPoint's `p:animMotion` with origin
**  `layout`); each move starts where the element's earlier moves of the
**  document left it -- an appended explainer's first move where the last
**  motion path of the sequence left it. A move along a connector follows
**  its corners (core/geometry's connectorPath) or its curves (a curved
**  connector as pptc routes it, written as `C` segments); the element's first move along
**  one puts it on the connector's start -- its centre on the start
**  point, the element's frame changed on the slide --, unless the
**  sequence appended to moved it: then it crosses to the start first. A
**  send's path runs along the connector from the element's own place
**  (its frame stays: the path starts at the connector's start); an
**  arrival ring's jumps from the helper's place to where the packet
**  arrives.
*/

import type { Element } from "@xmldom/xmldom"
import { PptcError } from "../../infra/errors.js"
import { connectorCurve, connectorPath, toSlide, type Point } from "../../core/geometry.js"
import { EMU_PER_INCH } from "../../core/model.js"
import type { PlannedMotion } from "../../core/ops/registry.js"
import { chainOf, slideBoxOf, xfrmElement, xfrmOf } from "../xfrm.js"
import { childOf, childrenOf } from "../xml.js"

/**  where the moves of a pass left each element: its offset from its
     place on the slide (EMU)  */
export type Offsets = Map<Element, Point>

/**  a fraction of the slide as a motion path writes it  */
const fraction = (v: number): string => String(Number(v.toFixed(5)))

/**  one segment of a path: a line to a point, or a cubic Bézier curve
     to it (`c`: its two control points)  */
interface Segment {
    p: Point
    c?: [ Point, Point ]
}

/**  a path: its start and its segments  */
interface Path {
    start: Point
    segs: Segment[]
}

/**
 *  The path of a connector on the slide, from its start: its corners
 *  (straight, elbow) or its curves (`curvedConnector2`, `3`).
 *
 *  @param cxn - the connector
 *  @returns the path, null for a connector of another geometry
 */
const pathOf = (cxn: Element): Path | null => {
    const xf = xfrmOf(cxn)
    const geom = childOf(childOf(cxn, [ "p:spPr" ]), [ "a:prstGeom" ])
    if (xf === null || geom === null)
        return null
    const adj = [ "adj1", "adj2", "adj3" ].map((name) => {
        const gd = childrenOf(childOf(geom, [ "a:avLst" ]), [ "a:gd" ]).find((g) => g.getAttribute("name") === name)
        const m = /^val\s+(-?\d+)$/.exec(gd?.getAttribute("fmla") ?? "")
        return m === null ? undefined : Number(m[1])
    })
    const chain = chainOf(cxn)
    const at = (p: Point): Point => toSlide(chain, p)
    const prst = geom.getAttribute("prst") ?? ""
    const corners = connectorPath(xf, prst, adj)
    if (corners !== null) {
        const [ first, ...rest ] = corners.map(at)
        return { start: first as Point, segs: rest.map((p) => ({ p })) }
    }
    const curve = connectorCurve(xf, prst, adj)
    return curve === null ? null
        : { start: at(curve.start), segs: curve.curves.map(([ c1, c2, p ]): Segment => ({ p: at(p), c: [ at(c1), at(c2) ] })) }
}

/**  a path backwards: its segments in reverse, a curve's control points
     swapped  */
const reversed = (path: Path): Path => {
    const points = [ path.start, ...path.segs.map((s) => s.p) ]
    return { start: points.at(-1) as Point, segs: path.segs.map((s, i): Segment => ({ p: points[i] as Point,
        ...s.c !== undefined && { c: [ s.c[1], s.c[0] ] } })).reverse() }
}

/**  a path shifted by an offset  */
const shifted = (path: Path, by: Point): Path => {
    const move = (p: Point): Point => ({ x: p.x - by.x, y: p.y - by.y })
    return { start: move(path.start), segs: path.segs.map((s): Segment => ({ p: move(s.p),
        ...s.c !== undefined && { c: [ move(s.c[0]), move(s.c[1]) ] } })) }
}

/**  the end of a path  */
const endOf = (path: Path): Point => path.segs.at(-1)?.p ?? path.start

/**
 *  A path in PowerPoint's syntax: a line to a corner where the element
 *  already is draws no segment (also as written: a start read back from
 *  a path is as exact as its fractions); curves are written as they are.
 *
 *  @param path - the path (EMU, offsets from the element's place)
 *  @param size - the slide size (EMU)
 *  @returns the path, ending in `E`
 */
const written = (path: Path, size: { w: number, h: number }): string => {
    const text = (p: Point): string => `${fraction(p.x / size.w)} ${fraction(p.y / size.h)}`
    let out = `M ${text(path.start)} `
    let prev = { p: path.start, at: text(path.start) }
    for (const seg of path.segs) {
        const at = text(seg.p)
        const skip = seg.c === undefined && (Math.abs(seg.p.x - prev.p.x) + Math.abs(seg.p.y - prev.p.y) <= 1 || at === prev.at)
        prev = { p: seg.p, at }
        if (!skip)
            out += seg.c === undefined ? `L ${at} ` : `C ${text(seg.c[0])} ${text(seg.c[1])} ${at} `
    }
    return `${out}E`
}

/**  the centre of an element's box on the slide  */
const centreOf = (box: { x: number, y: number, w: number, h: number }): Point => ({ x: box.x + box.w / 2, y: box.y + box.h / 2 })

/**
 *  The motion path of one move: from where the element's earlier moves
 *  left it (or the sequence appended to, `from`), by an offset, to a
 *  place, or along a connector (the first move along one puts the
 *  element on its start); of a send: along a connector from the
 *  element's place; of an arrival ring: from the helper's place to the
 *  arrival.
 *
 *  @param motion - the move as planned
 *  @param shape - the element that moves
 *  @param connector - the connector of a move along one, a send or a
 *                     ring, else null
 *  @param target - the element a ring's connector arrives at, else null
 *  @param size - the slide size (EMU)
 *  @param offsets - where the moves so far left the elements (updated)
 *  @param label - the element's address for messages
 *  @returns the path (PowerPoint's syntax, ending in `E`)
 *  @throws PptcError E_ENGINE for an element without a frame of its own;
 *          E_SCHEMA for a connector of another geometry
 */
export const motionPath = (motion: PlannedMotion, shape: Element, connector: Element | null, target: Element | null,
    size: { w: number, h: number }, offsets: Offsets, label: string): string => {
    const box = slideBoxOf(shape)
    if (box === null)
        throw new PptcError("E_ENGINE", `'${label}' has no frame of its own to move from`)
    const start = motion.first ? { x: 0, y: 0 } : motion.from !== undefined ? { x: motion.from.x * size.w, y: motion.from.y * size.h }
        : offsets.get(shape) ?? { x: 0, y: 0 }
    let path: Path
    switch (motion.kind) {
        case "by":
            path = { start, segs: [ { p: { x: start.x + motion.dx * EMU_PER_INCH, y: start.y + motion.dy * EMU_PER_INCH } } ] }
            break
        case "to":
            path = { start, segs: [ { p: { x: motion.x === null ? start.x : motion.x * EMU_PER_INCH - box.x,
                y: motion.y === null ? start.y : motion.y * EMU_PER_INCH - box.y } } ] }
            break
        default: {
            const found = connector === null ? null : pathOf(connector)
            if (found === null)
                throw new PptcError("E_SCHEMA", `connector '${motion.label}' is neither straight, elbow nor curved as pptc routes it `
                    + `(a curve edited in PowerPoint): '${label}' cannot follow it -- route it anew (el.add a connector with route 'curved')`)
            const along = motion.reverse ? reversed(found) : found
            if (motion.kind === "ripple") {
                const arrival = target === null ? null : slideBoxOf(target)
                const at = arrival === null ? endOf(along) : centreOf(arrival)
                const centre = centreOf(box)
                path = { start: { x: 0, y: 0 }, segs: [ { p: { x: at.x - centre.x, y: at.y - centre.y } } ] }
                break
            }
            let centre = centreOf(box)
            if (motion.kind === "along" && motion.first) {
                /*  the element onto the connector's start (a top-level
                    element: its frame is on the slide)  */
                const off = childOf(xfrmElement(shape), [ "a:off" ])
                off?.setAttribute("x", String(Math.round(along.start.x - box.w / 2)))
                off?.setAttribute("y", String(Math.round(along.start.y - box.h / 2)))
                centre = along.start
            }
            const rel = shifted(along, centre)
            path = motion.kind === "send" || motion.first ? rel : { start, segs: [ { p: rel.start }, ...rel.segs ] }
        }
    }
    offsets.set(shape, endOf(path))
    return written(path, size)
}
