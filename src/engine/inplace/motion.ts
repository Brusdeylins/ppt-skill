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
**  its corners (core/geometry's connectorPath); the element's first move
**  along one puts it on the connector's start -- its centre on the start
**  point, the element's frame changed on the slide --, unless the
**  sequence appended to moved it: then it crosses to the start first.
*/

import type { Element } from "@xmldom/xmldom"
import { PptcError } from "../../infra/errors.js"
import { connectorPath, toSlide, type Point } from "../../core/geometry.js"
import { EMU_PER_INCH } from "../../core/model.js"
import type { PlannedMotion } from "../../core/ops/registry.js"
import { chainOf, slideBoxOf, xfrmElement, xfrmOf } from "../xfrm.js"
import { childOf, childrenOf } from "../xml.js"

/**  where the moves of a pass left each element: its offset from its
     place on the slide (EMU)  */
export type Offsets = Map<Element, Point>

/**  a fraction of the slide as a motion path writes it  */
const fraction = (v: number): string => String(Number(v.toFixed(5)))

/**  the corners of a connector on the slide, from its start  */
const cornersOf = (cxn: Element): Point[] | null => {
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
    return connectorPath(xf, geom.getAttribute("prst") ?? "", adj)?.map((p) => toSlide(chain, p)) ?? null
}

/**
 *  The motion path of one move: from where the element's earlier moves
 *  left it (or the sequence appended to, `from`), by an offset, to a
 *  place, or along a connector (the first move along one puts the
 *  element on its start).
 *
 *  @param motion - the move as planned
 *  @param shape - the element that moves
 *  @param connector - the connector of a move along one, else null
 *  @param size - the slide size (EMU)
 *  @param offsets - where the moves so far left the elements (updated)
 *  @param label - the element's address for messages
 *  @returns the path (PowerPoint's syntax, ending in `E`)
 *  @throws PptcError E_ENGINE for an element without a frame of its own,
 *          a connector of another geometry
 */
export const motionPath = (motion: PlannedMotion, shape: Element, connector: Element | null, size: { w: number, h: number },
    offsets: Offsets, label: string): string => {
    const box = slideBoxOf(shape)
    if (box === null)
        throw new PptcError("E_ENGINE", `'${label}' has no frame of its own to move from`)
    const start = motion.first ? { x: 0, y: 0 } : motion.from !== undefined ? { x: motion.from.x * size.w, y: motion.from.y * size.h }
        : offsets.get(shape) ?? { x: 0, y: 0 }
    let points: Point[]
    switch (motion.kind) {
        case "by":
            points = [ start, { x: start.x + motion.dx * EMU_PER_INCH, y: start.y + motion.dy * EMU_PER_INCH } ]
            break
        case "to":
            points = [ start, { x: motion.x === null ? start.x : motion.x * EMU_PER_INCH - box.x,
                y: motion.y === null ? start.y : motion.y * EMU_PER_INCH - box.y } ]
            break
        case "along": {
            const corners = connector === null ? null : cornersOf(connector)
            if (corners === null)
                throw new PptcError("E_ENGINE", `connector '${motion.label}' is neither straight nor elbow: '${label}' cannot follow it`)
            if (motion.reverse)
                corners.reverse()
            const first = corners[0] as Point
            let center = { x: box.x + box.w / 2, y: box.y + box.h / 2 }
            if (motion.first) {
                /*  the element onto the connector's start (a top-level
                    element: its frame is on the slide)  */
                const off = childOf(xfrmElement(shape), [ "a:off" ])
                off?.setAttribute("x", String(Math.round(first.x - box.w / 2)))
                off?.setAttribute("y", String(Math.round(first.y - box.h / 2)))
                center = first
            }
            const rel = corners.map((p) => ({ x: p.x - center.x, y: p.y - center.y }))
            points = motion.first ? rel : [ start, ...rel ]
        }
    }
    offsets.set(shape, points.at(-1) as Point)
    /*  a corner where the element already is draws no segment (also as
        written: a start read back from a path is as exact as its
        fractions)  */
    const written = points.map((p) => `${fraction(p.x / size.w)} ${fraction(p.y / size.h)}`)
    const [ head, ...rest ] = written.filter((p, i) => i === 0 || (Math.abs((points[i] as Point).x - (points[i - 1] as Point).x)
        + Math.abs((points[i] as Point).y - (points[i - 1] as Point).y) > 1 && p !== written[i - 1]))
    return `M ${head ?? "0 0"} ${rest.map((p) => `L ${p} `).join("")}E`
}
