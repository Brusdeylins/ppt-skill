/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Unit: the plane geometry of groups and connectors -- a point mapped
**  through a group's child space (scaled, rotated, mirrored) and back,
**  the frame a group's child shows on the slide, the connection sites,
**  and the routes: every routed connector starts and ends at its ends,
**  an elbow leaves its start along the start site's direction and enters
**  its end against the end site's direction; the path a connector
**  draws (an explainer's token follows it) runs through the same corners.
*/

import { describe, expect, it } from "vitest"
import { SIDE_DIRS, childToParent, connectorCurve, connectorEnds, connectorPath, facingSide, fromSlide, parentToChild, routeConnector,
    routeOf, sideOfSite, siteAt, siteIndex, slideFrame, toSlide, type Point, type Side, type Xfrm } from "../../src/core/geometry.js"

/**  a transform  */
const xf = (x: number, y: number, w: number, h: number, more: Partial<Xfrm> = {}): Xfrm =>
    ({ x, y, w, h, rot: 0, flipH: false, flipV: false, ...more })

/**  a point rounded to 1/1000  */
const r = (p: Point): Point => ({ x: Math.round(p.x * 1000) / 1000 + 0, y: Math.round(p.y * 1000) / 1000 + 0 })

/**  the points of a routed connector's path on the slide: a straight
     line, an elbow of two to five segments (a curve by the corners of
     the elbow of its segments)  */
const pathOf = (geo: ReturnType<typeof routeConnector>): Point[] => {
    const box = xf(geo.x, geo.y, geo.w, geo.h, { rot: geo.rot, flipH: geo.flipH, flipV: geo.flipV })
    return (connectorPath(box, geo.prst.replace(/^curved/, "bent"), geo.adj) ?? []).map(r)
}

/**  the unit direction from one point to another  */
const dir = (a: Point, b: Point): Point => {
    const len = Math.hypot(b.x - a.x, b.y - a.y)
    return r({ x: (b.x - a.x) / len, y: (b.y - a.y) / len })
}

describe("group transforms", () => {
    it("maps a child point through a scaled group and back", () => {
        const g = xf(100, 100, 300, 150, { ch: { x: 0, y: 0, w: 600, h: 300 } })
        expect(childToParent(g, { x: 400, y: 0 })).toEqual({ x: 300, y: 100 })
        expect(r(parentToChild(g, { x: 300, y: 100 }))).toEqual({ x: 400, y: 0 })
    })

    it("maps through a rotated and mirrored group and back", () => {
        const g = xf(0, 0, 200, 100, { rot: 90, flipH: true, ch: { x: 50, y: 50, w: 200, h: 100 } })
        for (const p of [ { x: 50, y: 50 }, { x: 250, y: 150 }, { x: 120, y: 70 } ])
            expect(r(parentToChild(g, childToParent(g, p)))).toEqual(r(p))
        /*  the child space's top-left corner: mirrored to the top-right,
            turned by 90 degrees to the bottom-right  */
        expect(r(childToParent(g, { x: 50, y: 50 }))).toEqual({ x: 150, y: 150 })
    })

    it("gives a nested child its frame on the slide", () => {
        const chain = [ xf(10, 10, 30, 15, { ch: { x: 0, y: 0, w: 60, h: 30 } }), xf(0, 25, 20, 5, { ch: { x: 0, y: 0, w: 20, h: 5 } }) ]
        expect(slideFrame(chain, xf(0, 0, 20, 5))).toEqual({ x: 10, y: 22.5, w: 10, h: 2.5, rot: 0 })
        expect(r(fromSlide(chain, toSlide(chain, { x: 3, y: 4 })))).toEqual({ x: 3, y: 4 })
    })
})

describe("connection sites", () => {
    it("knows the sides of rectangles, ellipses and triangles", () => {
        expect([ "top", "left", "bottom", "right" ].map((s) => siteIndex("rect", s as Side))).toEqual([ 0, 1, 2, 3 ])
        expect([ "top", "left", "bottom", "right" ].map((s) => siteIndex("ellipse", s as Side))).toEqual([ 0, 2, 4, 6 ])
        expect([ "top", "left", "bottom", "right" ].map((s) => siteIndex("triangle", s as Side))).toEqual([ 0, 1, 3, 5 ])
        expect([ "top", "left", "bottom", "right" ].map((s) => siteIndex("snip1Rect", s as Side))).toEqual([ 3, 2, 1, 0 ])
        expect([ "top", "left", "bottom", "right" ].map((s) => siteIndex("round2SameRect", s as Side))).toEqual([ 3, 2, 1, 0 ])
        expect(siteAt("snip1Rect", 0)).toEqual({ x: 1, y: 0.5, side: "right" })
        expect(siteIndex(null, "right")).toBe(3)
        expect(siteIndex("cloud", "right")).toBeNull()
        expect(siteAt("triangle", 1)).toEqual({ x: 0.25, y: 0.5, side: "left" })
        expect(sideOfSite("ellipse", 1)).toBeNull()
        expect(sideOfSite("ellipse", 6)).toBe("right")
    })

    it("faces the other end along the dominant axis", () => {
        expect(facingSide({ x: 0, y: 0 }, { x: 5, y: 2 })).toBe("right")
        expect(facingSide({ x: 0, y: 0 }, { x: -1, y: -3 })).toBe("top")
    })

    it("names the path of the connector presets", () => {
        expect([ "straightConnector1", "bentConnector3", "curvedConnector2", "line", null ].map(routeOf))
            .toEqual([ "straight", "elbow", "curved", null, null ])
    })
})

describe("routes", () => {
    const sides: Side[] = [ "top", "right", "bottom", "left" ]
    const points: Point[] = [ { x: 0, y: 0 }, { x: 400, y: 100 }, { x: -300, y: 250 }, { x: 50, y: -400 }, { x: -200, y: -150 } ]

    it("draws a straight connector between its ends, flipped as needed", () => {
        for (const a of points)
            for (const b of points.filter((p) => p !== a)) {
                const path = pathOf(routeConnector("straight", { point: a, dir: null }, { point: b, dir: null }, 25))
                expect(path).toEqual([ r(a), r(b) ])
            }
    })

    it("leaves and enters an elbow along the sites' directions", () => {
        for (const a of points)
            for (const b of points.filter((p) => p !== a && p.x !== a.x && p.y !== a.y))
                for (const sa of sides)
                    for (const sb of sides) {
                        const geo = routeConnector("elbow", { point: a, dir: SIDE_DIRS[sa] }, { point: b, dir: SIDE_DIRS[sb] }, 25)
                        const path = pathOf(geo)
                        expect(path[0]).toEqual(r(a))
                        expect(path.at(-1)).toEqual(r(b))
                        const horizontal = (s: Side): boolean => s === "left" || s === "right"
                        /*  two or three segments where the sides allow, a stub
                            out of (or into) a side facing away  */
                        const toward = (s: Side, from: Point, to: Point): boolean =>
                            SIDE_DIRS[s].x * (to.x - from.x) + SIDE_DIRS[s].y * (to.y - from.y) > 0
                        const plain = horizontal(sa) === horizontal(sb) ? toward(sa, a, b) || toward(sb, b, a)
                            : toward(sa, a, b) && toward(sb, b, a)
                        expect(geo.prst).toBe(horizontal(sa) === horizontal(sb)
                            ? plain ? "bentConnector3" : "bentConnector5" : plain ? "bentConnector2" : "bentConnector4")
                        /*  the first segment leaves the start's side, the last
                            one enters the end's side; every one runs along an
                            axis  */
                        expect(dir(path[0] as Point, path[1] as Point)).toEqual(r(SIDE_DIRS[sa]))
                        expect(dir(path.at(-2) as Point, path.at(-1) as Point)).toEqual(r({ x: -SIDE_DIRS[sb].x, y: -SIDE_DIRS[sb].y }))
                        for (let i = 1; i < path.length; i++)
                            expect(Math.min(Math.abs((path[i] as Point).x - (path[i - 1] as Point).x),
                                Math.abs((path[i] as Point).y - (path[i - 1] as Point).y))).toBeLessThan(0.01)
                    }
    })

    it("leaves a side facing away from the other end by a stub of the margin", () => {
        /*  the start's right side faces away from an end on the left:
            out by 25, down halfway, across beyond the end, into its right
            side  */
        const away = routeConnector("elbow", { point: { x: 0, y: 0 }, dir: SIDE_DIRS.left },
            { point: { x: 400, y: 200 }, dir: SIDE_DIRS.right }, 25)
        expect(pathOf(away)).toEqual([ { x: 0, y: 0 }, { x: -25, y: 0 }, { x: -25, y: 100 }, { x: 425, y: 100 }, { x: 425, y: 200 },
            { x: 400, y: 200 } ])
        const down = routeConnector("elbow", { point: { x: 0, y: 0 }, dir: SIDE_DIRS.left },
            { point: { x: 400, y: 200 }, dir: SIDE_DIRS.top }, 25)
        expect(pathOf(down)).toEqual([ { x: 0, y: 0 }, { x: -25, y: 0 }, { x: -25, y: 100 }, { x: 400, y: 100 }, { x: 400, y: 200 } ])
        /*  a curve keeps its two or three segments  */
        expect(routeConnector("curved", { point: { x: 0, y: 0 }, dir: SIDE_DIRS.left },
            { point: { x: 400, y: 200 }, dir: SIDE_DIRS.right }, 25).prst).toBe("curvedConnector3")
    })

    it("runs an elbow's stubs and middle segment around the boxes of its ends where they would cross one", () => {
        type Box = { x: number, y: number, w: number, h: number }
        const whole = (geo: ReturnType<typeof routeConnector>): Point[] => pathOf(geo).map((p) => ({ x: Math.round(p.x), y: Math.round(p.y) }))
        const site = (b: Box, s: Side): Point => ({ x: b.x + b.w * (s === "left" ? 0 : s === "right" ? 1 : 0.5),
            y: b.y + b.h * (s === "top" ? 0 : s === "bottom" ? 1 : 0.5) })
        /*  whether a segment along an axis runs through a box's inside  */
        const inside = (path: Point[], b: Box): boolean => path.slice(1).some((q, i) => {
            const p = path[i] as Point
            const cut = (u: number, v: number, lo: number, hi: number): boolean => Math.min(Math.max(u, v), hi) - Math.max(Math.min(u, v), lo) > 0.01
            return p.y === q.y ? p.y > b.y && p.y < b.y + b.h && cut(p.x, q.x, b.x, b.x + b.w)
                : p.x > b.x && p.x < b.x + b.w && cut(p.y, q.y, b.y, b.y + b.h)
        })

        /*  the headline case: from the left side of A to the right side
            of B, the boxes side by side and overlapping on y -- halfway
            the middle segment ran through both; above both now (as near
            as below: the lesser way), out of and into the sides  */
        const a = { x: 200, y: 300, w: 200, h: 100 }
        const b = { x: 700, y: 320, w: 200, h: 100 }
        const from = { point: site(a, "left"), dir: SIDE_DIRS.left }
        const to = { point: site(b, "right"), dir: SIDE_DIRS.right }
        expect(whole(routeConnector("elbow", from, to, 25))).toEqual([ { x: 200, y: 350 }, { x: 175, y: 350 }, { x: 175, y: 360 },
            { x: 925, y: 360 }, { x: 925, y: 370 }, { x: 900, y: 370 } ])
        const around = routeConnector("elbow", { ...from, box: a }, { ...to, box: b }, 25)
        expect(around.prst).toBe("bentConnector5")
        expect(whole(around)).toEqual([ { x: 200, y: 350 }, { x: 175, y: 350 }, { x: 175, y: 275 }, { x: 925, y: 275 }, { x: 925, y: 370 },
            { x: 900, y: 370 } ])
        /*  a stub between boxes a margin apart: halfway in the gap  */
        const left = { x: -250, y: 0, w: 200, h: 100 }
        const home = { x: 0, y: 0, w: 200, h: 100 }
        expect(whole(routeConnector("elbow", { point: site(home, "top"), dir: SIDE_DIRS.top, box: home },
            { point: site(left, "right"), dir: SIDE_DIRS.right, box: left }, 25)))
            .toEqual([ { x: 100, y: 0 }, { x: 100, y: -25 }, { x: -25, y: -25 }, { x: -25, y: 50 }, { x: -50, y: 50 } ])

        /*  boxes at least two margins apart, every pair of sides, either
            way: a stubbed path runs through neither box, leaves and enters
            the sides; every other route is the one without the boxes  */
        const sides: Side[] = [ "top", "right", "bottom", "left" ]
        for (const [ one, size ] of [ [ { x: 0, y: 0, w: 200, h: 100 }, { w: 200, h: 100 } ], [ { x: 0, y: 0, w: 80, h: 260 }, { w: 300, h: 60 } ] ] as const)
            for (let dx = -500; dx <= 500; dx += 40)
                for (let dy = -400; dy <= 400; dy += 40) {
                    const other = { x: dx, y: dy, ...size }
                    if (dx > -size.w - 50 && dx < one.w + 50 && dy > -size.h - 50 && dy < one.h + 50)
                        continue
                    for (const [ p, q ] of [ [ one, other ], [ other, one ] ] as [ Box, Box ][])
                        for (const sp of sides)
                            for (const sq of sides) {
                                const start = { point: site(p, sp), dir: SIDE_DIRS[sp] }
                                const end = { point: site(q, sq), dir: SIDE_DIRS[sq] }
                                if (start.point.x === end.point.x || start.point.y === end.point.y)
                                    continue
                                const geo = routeConnector("elbow", { ...start, box: p }, { ...end, box: q }, 25)
                                const plain = routeConnector("elbow", start, end, 25)
                                const path = pathOf(geo)
                                if (geo.prst !== "bentConnector4" && geo.prst !== "bentConnector5") {
                                    expect(geo).toEqual(plain)
                                    continue
                                }
                                if (!inside(pathOf(plain), p) && !inside(pathOf(plain), q))
                                    expect(geo).toEqual(plain)
                                expect([ inside(path, p), inside(path, q) ]).toEqual([ false, false ])
                                expect([ path[0], path.at(-1) ]).toEqual([ r(start.point), r(end.point) ])
                                expect(dir(path[0] as Point, path[1] as Point)).toEqual(r(SIDE_DIRS[sp]))
                                expect(dir(path.at(-2) as Point, path.at(-1) as Point)).toEqual(r({ x: -SIDE_DIRS[sq].x, y: -SIDE_DIRS[sq].y }))
                            }
                }
    })

    it("puts a facing elbow's middle segment halfway, a same-way one beyond both ends", () => {
        const facing = routeConnector("elbow", { point: { x: 0, y: 0 }, dir: SIDE_DIRS.right }, { point: { x: 400, y: 200 }, dir: SIDE_DIRS.left }, 25)
        expect([ facing.prst, facing.adj, facing.rot ]).toEqual([ "bentConnector3", [ 50000 ], 0 ])
        const same = routeConnector("elbow", { point: { x: 0, y: 0 }, dir: SIDE_DIRS.right }, { point: { x: 400, y: 200 }, dir: SIDE_DIRS.right }, 100)
        expect(pathOf(same)[1]).toEqual({ x: 500, y: 0 })
        const down = routeConnector("curved", { point: { x: 0, y: 0 }, dir: SIDE_DIRS.bottom }, { point: { x: -300, y: 400 }, dir: SIDE_DIRS.top }, 25)
        expect([ down.prst, down.rot ]).toEqual([ "curvedConnector3", 90 ])
        expect(pathOf(down)).toEqual([ { x: 0, y: 0 }, { x: 0, y: 200 }, { x: -300, y: 200 }, { x: -300, y: 400 } ])
    })

    it("reads a connector's ends back from its transform", () => {
        const geo = routeConnector("elbow", { point: { x: 10, y: 500 }, dir: SIDE_DIRS.top }, { point: { x: 300, y: 20 }, dir: SIDE_DIRS.left }, 25)
        const ends = connectorEnds(xf(geo.x, geo.y, geo.w, geo.h, { rot: geo.rot, flipH: geo.flipH, flipV: geo.flipV }))
        expect([ r(ends.from), r(ends.to) ]).toEqual([ { x: 10, y: 500 }, { x: 300, y: 20 } ])
    })

    it("draws a connector's path through the corners of its geometry", () => {
        const corners = (geo: ReturnType<typeof routeConnector>): Point[] =>
            (connectorPath(xf(geo.x, geo.y, geo.w, geo.h, { rot: geo.rot, flipH: geo.flipH, flipV: geo.flipV }), geo.prst,
                geo.adj) ?? []).map(r)
        const ends = [ [ "right", "left" ], [ "bottom", "top" ], [ "top", "left" ], [ "right", "right" ], [ "left", "bottom" ] ] as const
        for (const [ a, b ] of ends)
            for (const to of [ { x: 400, y: 300 }, { x: -250, y: 180 }, { x: 320, y: -260 } ]) {
                const route = { point: { x: 0, y: 0 }, dir: SIDE_DIRS[a] }
                const end = { point: to, dir: SIDE_DIRS[b] }
                const elbow = routeConnector("elbow", route, end, 50)
                expect(corners(elbow)).toEqual(pathOf(elbow).map(r))
                expect(corners(routeConnector("straight", route, end, 50))).toEqual([ { x: 0, y: 0 }, r(to) ])
            }
        /*  the four- and five-segment presets of PowerPoint, by their
            adjustments (defaults: halfway)  */
        expect(connectorPath(xf(0, 0, 100, 200), "bentConnector4", [ 120000, 25000 ]))
            .toEqual([ { x: 0, y: 0 }, { x: 120, y: 0 }, { x: 120, y: 50 }, { x: 100, y: 50 }, { x: 100, y: 200 } ])
        expect(connectorPath(xf(0, 0, 100, 200), "bentConnector5", []))
            .toEqual([ { x: 0, y: 0 }, { x: 50, y: 0 }, { x: 50, y: 100 }, { x: 50, y: 100 }, { x: 50, y: 200 }, { x: 100, y: 200 } ])
        expect(connectorPath(xf(0, 0, 100, 200), "curvedConnector3", [])).toBeNull()
    })

    it("draws a curved connector's Bézier curves as its preset defines them, flipped and rotated", () => {
        expect(connectorCurve(xf(0, 0, 100, 200), "curvedConnector3", [])).toEqual({ start: { x: 0, y: 0 }, curves: [
            [ { x: 25, y: 0 }, { x: 50, y: 50 }, { x: 50, y: 100 } ], [ { x: 50, y: 150 }, { x: 75, y: 200 }, { x: 100, y: 200 } ] ] })
        expect(connectorCurve(xf(0, 0, 100, 200), "curvedConnector3", [ 20000 ])?.curves[0]).toEqual([ { x: 10, y: 0 }, { x: 20, y: 50 },
            { x: 20, y: 100 } ])
        expect(connectorCurve(xf(0, 0, 100, 200), "curvedConnector2", [])).toEqual({ start: { x: 0, y: 0 }, curves: [
            [ { x: 50, y: 0 }, { x: 100, y: 100 }, { x: 100, y: 200 } ] ] })
        /*  mirrored: the start at the box's top-right corner  */
        const flipped = connectorCurve(xf(0, 0, 100, 200, { flipH: true }), "curvedConnector2", [])
        expect([ flipped?.start, flipped?.curves[0]?.[2] ].map((p) => p === undefined ? p : r(p))).toEqual([ { x: 100, y: 0 }, { x: 0, y: 200 } ])
        /*  the routes' ends as routed, through the curve's end  */
        const geo = routeConnector("curved", { point: { x: 0, y: 0 }, dir: SIDE_DIRS.bottom }, { point: { x: -300, y: 400 }, dir: SIDE_DIRS.top }, 25)
        const curve = connectorCurve(xf(geo.x, geo.y, geo.w, geo.h, { rot: geo.rot, flipH: geo.flipH, flipV: geo.flipV }), geo.prst,
            geo.adj)
        expect([ curve?.start, curve?.curves.at(-1)?.[2] ].map((p) => p === undefined ? p : r(p))).toEqual([ { x: 0, y: 0 }, { x: -300, y: 400 } ])
        expect(connectorCurve(xf(0, 0, 100, 200), "curvedConnector4", [])).toBeNull()
    })
})

describe("routes between aligned ends", () => {
    /*  EMU and the margin the engine routes with; the least extent of a
        box an adjustment reaching beyond it is a fraction of: 1 pt; an
        adjustment places a corner to 1/100000 of the box  */
    const IN = 914400
    const MARGIN = IN / 4
    const LEAST = 12700
    type Box = { x: number, y: number, w: number, h: number }
    const site = (b: Box, s: Side): Point => ({ x: b.x + b.w * (s === "left" ? 0 : s === "right" ? 1 : 0.5),
        y: b.y + b.h * (s === "top" ? 0 : s === "bottom" ? 1 : 0.5) })
    const box = (x: number, y: number, w: number, h: number): Box => ({ x: x * IN, y: y * IN, w: w * IN, h: h * IN })
    const far = (a: Point, b: Point): number => Math.hypot(a.x - b.x, a.y - b.y)

    /*  the path a routed connector draws as the engine writes it (its box
        in whole EMU, a curve by the corners of the elbow of its segments),
        without segments shorter than 1 EMU  */
    const drawn = (geo: ReturnType<typeof routeConnector>): Point[] =>
        (connectorPath(xf(Math.round(geo.x), Math.round(geo.y), Math.round(geo.w), Math.round(geo.h), { rot: geo.rot, flipH: geo.flipH,
            flipV: geo.flipV }), geo.prst.replace(/^curved/, "bent"), geo.adj) ?? [])
            .filter((p, i, all) => i === 0 || far(p, all[i - 1] as Point) > 1)

    /*  whether a segment along an axis runs through a box's inside (by
        more than 1 EMU)  */
    const through = (path: Point[], b: Box): boolean => path.slice(1).some((q, i) => {
        const p = path[i] as Point
        const cut = (u: number, v: number, lo: number, hi: number): boolean => Math.min(Math.max(u, v), hi) - Math.max(Math.min(u, v), lo) > 1
        return Math.abs(p.y - q.y) < 1 ? p.y > b.y + 1 && p.y < b.y + b.h - 1 && cut(p.x, q.x, b.x, b.x + b.w)
            : p.x > b.x + 1 && p.x < b.x + b.w - 1 && cut(p.y, q.y, b.y, b.y + b.h)
    })

    /*  a route from a side of one box to a side of another (with a
        margin, the least extent 1/18 of it in whole units): every
        adjustment a 32-bit integer; the drawn path starts at the start's
        site and ends less than twice the least extent off the end's (an
        end moved away from its element), leaves the start's side and
        enters the end's along them, runs through neither box  */
    const routed = (route: "elbow" | "curved", p: Box, sp: Side, q: Box, sq: Side, margin = MARGIN):
        { geo: ReturnType<typeof routeConnector>, path: Point[] } => {
        const geo = routeConnector(route, { point: site(p, sp), dir: SIDE_DIRS[sp], box: p }, { point: site(q, sq), dir: SIDE_DIRS[sq], box: q },
            margin)
        for (const a of geo.adj)
            expect(Number.isInteger(a) && a >= -2147483648 && a <= 2147483647).toBe(true)
        const path = drawn(geo)
        expect(far(path[0] as Point, site(p, sp))).toBeLessThanOrEqual(1)
        expect(far(path.at(-1) as Point, site(q, sq))).toBeLessThan(2 * Math.max(1, Math.round(margin / 18)))
        expect(dir(path[0] as Point, path[1] as Point)).toEqual(r(SIDE_DIRS[sp]))
        expect(dir(path.at(-2) as Point, path.at(-1) as Point)).toEqual(r({ x: -SIDE_DIRS[sq].x, y: -SIDE_DIRS[sq].y }))
        expect([ through(path, p), through(path, q) ]).toEqual([ false, false ])
        return { geo, path }
    }

    /*  how far a path runs beyond a side of two boxes (the outer one)  */
    const beyond = (path: Point[], s: Side, p: Box, q: Box): number => {
        const along = (v: Point): number => v.x * SIDE_DIRS[s].x + v.y * SIDE_DIRS[s].y
        return Math.max(...path.map(along)) - Math.max(along(site(p, s)), along(site(q, s)))
    }

    /*  two boxes stacked (one x and width) and in a row (one y and
        height), the second one shifted along the aligned axis by `off`
        EMU: exactly aligned, or nearly (rounded frames)  */
    const offs = [ 0, 0.5, -0.5, 1, -1, 7, -7, 40, -40 ]
    const stacked = (off: number): [ Box, Box ] => [ box(2, 2, 2.5, 0.9), { ...box(2, 4, 2.5, 0.9), x: 2 * IN + off } ]
    const row = (off: number): [ Box, Box ] => [ box(1, 2, 2, 1), { ...box(5, 2, 2, 1), y: 2 * IN + off } ]

    it("loops between sides facing the same way a margin beyond them, ends aligned or nearly so", () => {
        for (const off of offs)
            for (const route of [ "elbow", "curved" ] as const)
                for (const [ [ p, q ], sides ] of [ [ stacked(off), [ "right", "left" ] ], [ row(off), [ "top", "bottom" ] ] ] as [ [ Box, Box ], Side[] ][])
                    for (const s of sides)
                        for (const [ one, other ] of [ [ q, p ], [ p, q ] ]) {
                            /*  "Retry": from the lower box's side up to the upper one's  */
                            const { geo, path } = routed(route, one as Box, s, other as Box, s)
                            expect(geo.prst).toBe(route === "elbow" ? "bentConnector3" : "curvedConnector3")
                            expect(beyond(path, s, p, q)).toBeGreaterThanOrEqual(MARGIN - 1)
                            expect(beyond(path, s, p, q)).toBeLessThanOrEqual(MARGIN + LEAST + 1)
                        }
    })

    it("leaves and enters sides facing away from aligned centres by stubs of the margin, around both boxes", () => {
        for (const off of offs) {
            const [ a, b ] = row(off)
            const [ top, bottom ] = stacked(off)
            for (const [ p, sp, q, sq ] of [ [ b, "right", a, "left" ], [ a, "left", b, "right" ], [ bottom, "bottom", top, "top" ],
                [ top, "top", bottom, "bottom" ] ] as [ Box, Side, Box, Side ][]) {
                const { geo, path } = routed("elbow", p, sp, q, sq)
                expect(geo.prst).toBe("bentConnector5")
                expect(far(path[0] as Point, path[1] as Point)).toBeCloseTo(MARGIN, -2)
                expect(far(path.at(-2) as Point, path.at(-1) as Point)).toBeCloseTo(MARGIN, -2)
            }
        }
    })

    it("routes a same-way elbow around a box lying in front of its side, else as before", () => {
        const a = box(1, 2, 1, 1)
        const b = box(3, 1.8, 1, 1.5)
        /*  the loop beyond B ran through B: out into the gap, around B,
            into its side  */
        const { geo, path } = routed("elbow", a, "right", b, "right")
        expect(geo.prst).toBe("bentConnector5")
        expect(far(path[1] as Point, { x: 2.5 * IN, y: 2.5 * IN })).toBeLessThan(50)
        expect(beyond(path, "right", a, b)).toBeCloseTo(MARGIN, -2)
        /*  the same boxes without their bounds, and a loop clear of them:
            three segments as before  */
        expect(routeConnector("elbow", { point: site(a, "right"), dir: SIDE_DIRS.right }, { point: site(b, "right"), dir: SIDE_DIRS.right },
            MARGIN).prst).toBe("bentConnector3")
        const clear = box(3, 3.5, 1, 1)
        const plain = routeConnector("elbow", { point: site(a, "right"), dir: SIDE_DIRS.right }, { point: site(clear, "right"), dir: SIDE_DIRS.right },
            MARGIN)
        expect(routed("elbow", a, "right", clear, "right").geo).toEqual(plain)
    })

    it("runs a stubbed elbow between boxes closer than two margins with less clearance", () => {
        /*  0.1 inch apart: halfway in the gap, not through B  */
        const a = box(1, 2, 2, 1)
        const b = box(3.1, 1, 2, 2)
        const { geo, path } = routed("elbow", a, "right", b, "top")
        expect(geo.prst).toBe("bentConnector4")
        expect(far(path[1] as Point, { x: 3.05 * IN, y: 2.5 * IN })).toBeLessThan(50)
    })

    /*  boxes whose sites line up exactly across the axes of their sides
        (inches, scaled as in a group's child space): a wide box; one
        below it whose right edge lies under the wide one's centre; one on
        its right whose top lies at the wide one's middle -- "Feedback"
        from the lower box's right side up into the wide one's top,
        "Around" from the wide box's left side into the right one's top,
        and back  */
    const across = (scale: number): { wide: Box, left: Box, low: Box, pairs: [ Box, Side, Box, Side ][] } => {
        const at = (x: number, y: number, w: number, h: number): Box => ({ x: x * IN * scale, y: y * IN * scale, w: w * IN * scale,
            h: h * IN * scale })
        const wide = at(1, 1, 4, 1)
        const left = at(1, 3, 2, 1)
        const low = at(6, 1.5, 2, 1)
        return { wide, left, low,
            pairs: [ [ left, "right", wide, "top" ], [ wide, "top", left, "right" ], [ wide, "left", low, "top" ], [ low, "top", wide, "left" ] ] }
    }

    it("leaves and enters sides on different axes facing away from ends aligned across them, around both boxes", () => {
        /*  a stub out of (or into) the side facing away, around both
            boxes: the box a point wide on the aligned axis, not a line
            through the wide box  */
        const { wide, left, pairs } = across(1)
        for (const [ p, sp, q, sq ] of pairs) {
            const { geo } = routed("elbow", p, sp, q, sq)
            expect(geo.prst).toBe("bentConnector4")
            expect(Math.min(geo.w, geo.h)).toBe(LEAST)
        }
        expect(routed("elbow", left, "right", wide, "top").path).toEqual([ site(left, "right"), { x: 5.25 * IN, y: 3.5 * IN },
            { x: 5.25 * IN, y: 0.75 * IN }, { x: 3 * IN + LEAST, y: 0.75 * IN }, { x: 3 * IN + LEAST, y: IN } ])

        /*  a curve keeps its two segments between the sites  */
        for (const [ p, sp, q, sq ] of pairs) {
            const geo = routeConnector("curved", { point: site(p, sp), dir: SIDE_DIRS[sp], box: p }, { point: site(q, sq), dir: SIDE_DIRS[sq], box: q },
                MARGIN)
            expect([ geo.prst, geo.adj ]).toEqual([ "curvedConnector2", [] ])
            const ends = connectorEnds(xf(geo.x, geo.y, geo.w, geo.h, { rot: geo.rot, flipH: geo.flipH, flipV: geo.flipV }))
            expect([ r(ends.from), r(ends.to) ]).toEqual([ r(site(p, sp)), r(site(q, sq)) ])
        }
    })

    it("routes ends aligned across the axes with a margin other than a quarter inch: the least extent 1/18 of it", () => {
        /*  a group's child space scaled by 0.37, and by 1/28575 (an inch
            32 units, a margin of 8: the least extent one unit)  */
        for (const scale of [ 0.37, 1 / 28575 ]) {
            const margin = MARGIN * scale
            for (const [ p, sp, q, sq ] of across(scale).pairs) {
                const { geo } = routed("elbow", p, sp, q, sq, margin)
                expect(geo.prst).toBe("bentConnector4")
                expect(Math.min(geo.w, geo.h)).toBe(Math.max(1, Math.round(margin / 18)))
            }
        }
    })

    it("routes ends aligned across the axes with a free end on the glued side's axis", () => {
        /*  a free end (at the other site, no box) follows the glued side's
            axis: a line where the sides face each other, else five
            segments out of (or into) the glued side around its box  */
        const { wide, left, low, pairs } = across(1)
        for (const [ p, sp, q, sq ] of pairs) {
            const free = routeConnector("elbow", { point: site(p, sp), dir: null }, { point: site(q, sq), dir: SIDE_DIRS[sq], box: q }, MARGIN)
            const loose = routeConnector("elbow", { point: site(p, sp), dir: SIDE_DIRS[sp], box: p }, { point: site(q, sq), dir: null }, MARGIN)
            for (const [ geo, glued, side, start ] of [ [ free, q, sq, false ], [ loose, p, sp, true ] ] as [ ReturnType<typeof routeConnector>, Box,
                Side, boolean ][]) {
                expect(geo.adj.every((a) => Number.isInteger(a) && a >= -2147483648 && a <= 2147483647)).toBe(true)
                const path = drawn(geo)
                expect(far(path[0] as Point, site(p, sp))).toBeLessThanOrEqual(1)
                expect(far(path.at(-1) as Point, site(q, sq))).toBeLessThan(2 * LEAST)
                expect(through(path, glued)).toBe(false)
                if (geo.prst === "bentConnector5")
                    expect(start ? dir(path[0] as Point, path[1] as Point) : dir(path.at(-2) as Point, path.at(-1) as Point))
                        .toEqual(r(start ? SIDE_DIRS[side] : { x: -SIDE_DIRS[side].x, y: -SIDE_DIRS[side].y }))
            }
        }
        expect(routeConnector("elbow", { point: site(left, "right"), dir: null }, { point: site(wide, "top"), dir: SIDE_DIRS.top, box: wide },
            MARGIN).prst).toBe("bentConnector5")
        expect(routeConnector("elbow", { point: site(wide, "left"), dir: SIDE_DIRS.left, box: wide }, { point: site(low, "top"), dir: null },
            MARGIN).prst).toBe("bentConnector5")
    })

    it("writes no adjustment beyond a 32-bit integer", () => {
        /*  a detour 500 inches beyond a box barely thicker than the least
            extent  */
        const tall = box(0, 0, 1, 1000)
        const other = { ...box(2, 499.5, 1, 1), y: 499.5 * IN + 13000 }
        const geo = routeConnector("elbow", { point: site(other, "right"), dir: SIDE_DIRS.right, box: other },
            { point: site(tall, "left"), dir: SIDE_DIRS.left, box: tall }, MARGIN)
        expect(geo.adj.every((a) => a >= -2147483648 && a <= 2147483647)).toBe(true)
    })
})
