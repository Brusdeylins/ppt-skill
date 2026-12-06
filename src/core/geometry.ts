/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/geometry: the plane geometry of shapes, groups and connectors --
**  pure math over the numbers of an OOXML transform (`a:xfrm`): a point
**  of a shape or of a group's child space mapped to its parent's and back,
**  the connection sites of the preset geometries pptc glues connectors to,
**  and the route of a connector between two ends (its preset connector
**  geometry, box, rotation, flips and adjustment). Units are the caller's
**  (EMU in the engine).
*/

/**  a point (or a direction) in the plane, y downwards  */
export interface Point {
    x: number
    y: number
}

/**  An OOXML transform: the box in the parent's coordinates, the
     rotation clockwise in degrees and the flips -- and for a group the
     box of its child space (`a:chOff`/`a:chExt`).  */
export interface Xfrm {
    x: number
    y: number
    w: number
    h: number
    rot: number
    flipH: boolean
    flipV: boolean
    /**  a group's child offset and extent, absent on a shape  */
    ch?: { x: number, y: number, w: number, h: number }
}

/**  the groups an element lies in, outermost first  */
export type Chain = Xfrm[]

/**  a vector turned by an angle (degrees, clockwise with y downwards)  */
const turn = (v: Point, deg: number): Point => {
    if (deg === 0)
        return v
    const rad = deg * Math.PI / 180
    const cos = Math.cos(rad)
    const sin = Math.sin(rad)
    return { x: v.x * cos - v.y * sin, y: v.x * sin + v.y * cos }
}

/**  the center of a transform's box  */
const centerOf = (xf: Xfrm): Point => ({ x: xf.x + xf.w / 2, y: xf.y + xf.h / 2 })

/**  a point of the box as the transform shows it: mirrored by its flips
     about the box center, then rotated about it  */
const orient = (xf: Xfrm, p: Point): Point => {
    const c = centerOf(xf)
    const v = turn({ x: (p.x - c.x) * (xf.flipH ? -1 : 1), y: (p.y - c.y) * (xf.flipV ? -1 : 1) }, xf.rot)
    return { x: c.x + v.x, y: c.y + v.y }
}

/**  the inverse of `orient`  */
const unorient = (xf: Xfrm, p: Point): Point => {
    const c = centerOf(xf)
    const v = turn({ x: p.x - c.x, y: p.y - c.y }, -xf.rot)
    return { x: c.x + v.x * (xf.flipH ? -1 : 1), y: c.y + v.y * (xf.flipV ? -1 : 1) }
}

/**  the scale of a group's child space in its parent's (1 without a child
     box or for a degenerate one)  */
export const scaleOf = (g: Xfrm): Point => ({
    x: g.ch !== undefined && g.ch.w !== 0 && g.w !== 0 ? g.w / g.ch.w : 1,
    y: g.ch !== undefined && g.ch.h !== 0 && g.h !== 0 ? g.h / g.ch.h : 1
})

/**
 *  Map a point of a shape's own box (0..w, 0..h, before its flips and
 *  rotation) to its parent's coordinates.
 *
 *  @param xf - the shape's transform
 *  @param p - the point in the box
 *  @returns the point in the parent's coordinates
 */
export const localToParent = (xf: Xfrm, p: Point): Point =>
    orient(xf, { x: xf.x + p.x, y: xf.y + p.y })

/**
 *  Map a point of a group's child space to the group's parent.
 *
 *  @param g - the group's transform
 *  @param p - the point in the child space
 *  @returns the point in the parent's coordinates
 */
export const childToParent = (g: Xfrm, p: Point): Point => {
    const s = scaleOf(g)
    const ch = g.ch ?? g
    return orient(g, { x: g.x + (p.x - ch.x) * s.x, y: g.y + (p.y - ch.y) * s.y })
}

/**
 *  Map a point of a group's parent into the group's child space.
 *
 *  @param g - the group's transform
 *  @param p - the point in the parent's coordinates
 *  @returns the point in the child space
 */
export const parentToChild = (g: Xfrm, p: Point): Point => {
    const s = scaleOf(g)
    const ch = g.ch ?? g
    const q = unorient(g, p)
    return { x: ch.x + (q.x - g.x) / s.x, y: ch.y + (q.y - g.y) / s.y }
}

/**  a direction normalized to unit length (a zero one stays)  */
const unit = (d: Point): Point => {
    const len = Math.hypot(d.x, d.y)
    return len === 0 ? d : { x: d.x / len, y: d.y / len }
}

/**
 *  A direction of a shape's own box as the shape shows it (its flips and
 *  rotation applied).
 *
 *  @param xf - the shape's transform
 *  @param d - the direction in its box
 *  @returns the direction in its parent's coordinates
 */
export const dirOfShape = (xf: Xfrm, d: Point): Point =>
    unit(turn({ x: d.x * (xf.flipH ? -1 : 1), y: d.y * (xf.flipV ? -1 : 1) }, xf.rot))

/**  a direction of a group's child space in the group's parent  */
const dirToParent = (g: Xfrm, d: Point): Point => {
    const s = scaleOf(g)
    return unit(turn({ x: d.x * s.x * (g.flipH ? -1 : 1), y: d.y * s.y * (g.flipV ? -1 : 1) }, g.rot))
}

/**  a direction of a group's parent in the group's child space  */
const dirToChild = (g: Xfrm, d: Point): Point => {
    const s = scaleOf(g)
    const v = turn(d, -g.rot)
    return unit({ x: v.x * (g.flipH ? -1 : 1) / s.x, y: v.y * (g.flipV ? -1 : 1) / s.y })
}

/**
 *  Map a point of the innermost group's child space (the slide's for an
 *  empty chain) to the slide.
 *
 *  @param chain - the groups, outermost first
 *  @param p - the point
 *  @returns the point on the slide
 */
export const toSlide = (chain: Chain, p: Point): Point =>
    chain.reduceRight((q, g) => childToParent(g, q), p)

/**
 *  Map a point of the slide into the innermost group's child space.
 *
 *  @param chain - the groups, outermost first
 *  @param p - the point on the slide
 *  @returns the point in the child space
 */
export const fromSlide = (chain: Chain, p: Point): Point =>
    chain.reduce((q, g) => parentToChild(g, q), p)

/**  a direction of the innermost group's child space on the slide  */
export const dirToSlide = (chain: Chain, d: Point): Point =>
    chain.reduceRight((v, g) => dirToParent(g, v), unit(d))

/**  a direction of the slide in the innermost group's child space  */
export const dirFromSlide = (chain: Chain, d: Point): Point =>
    chain.reduce((v, g) => dirToChild(g, v), unit(d))

/**
 *  The frame a shape shows on the slide: its box mapped through the
 *  groups it lies in -- the center exactly, the size scaled, the rotation
 *  the sum of its own and the groups' (a mirrored group reverses it).
 *
 *  @param chain - the groups the shape lies in, outermost first
 *  @param xf - the shape's transform in the innermost child space
 *  @returns the box on the slide and its rotation in degrees
 */
export const slideFrame = (chain: Chain, xf: Xfrm): { x: number, y: number, w: number, h: number, rot: number } => {
    const c = toSlide(chain, centerOf(xf))
    let w = xf.w
    let h = xf.h
    for (const g of chain) {
        const s = scaleOf(g)
        w *= s.x
        h *= s.y
    }
    /*  from the inside out: a mirrored group turns what lies in it the
        other way  */
    const rot = chain.reduceRight((sum, g) => (g.flipH !== g.flipV ? -sum : sum) + g.rot, xf.rot)
    return { x: c.x - w / 2, y: c.y - h / 2, w, h, rot: ((rot % 360) + 360) % 360 }
}

/**
 *  The transform a group's child takes in the group's parent when the
 *  group goes (ungroup): its center mapped through the group, its size
 *  scaled (the group's scales swapped for a child turned by a quarter),
 *  its flips joined with the group's, its rotation added to the group's
 *  (reversed under a single mirror). A child group keeps its child
 *  space, so what lies in it follows.
 *
 *  @param g - the group's transform (with its child space)
 *  @param xf - the child's transform in the group's child space
 *  @returns the child's transform in the group's parent
 */
export const bakeChild = (g: Xfrm, xf: Xfrm): Xfrm => {
    const s = scaleOf(g)
    const c = childToParent(g, centerOf(xf))
    const turned = ((xf.rot % 180) + 180) % 180
    const quarter = turned >= 45 && turned < 135
    const w = xf.w * (quarter ? s.y : s.x)
    const h = xf.h * (quarter ? s.x : s.y)
    const mirrored = g.flipH !== g.flipV
    const rot = (((mirrored ? -xf.rot : xf.rot) + g.rot) % 360 + 360) % 360
    return { x: c.x - w / 2, y: c.y - h / 2, w, h, rot, flipH: xf.flipH !== g.flipH, flipV: xf.flipV !== g.flipV,
        ...(xf.ch !== undefined && { ch: xf.ch }) }
}

/**
 *  The box a shape covers in its parent's coordinates: the bounds of its
 *  turned box.
 *
 *  @param xf - the shape's transform
 *  @returns the bounds
 */
export const coverBox = (xf: Xfrm): { x: number, y: number, w: number, h: number } => {
    const corners = [ { x: 0, y: 0 }, { x: xf.w, y: 0 }, { x: 0, y: xf.h }, { x: xf.w, y: xf.h } ].map((p) => localToParent(xf, p))
    const x = Math.min(...corners.map((p) => p.x))
    const y = Math.min(...corners.map((p) => p.y))
    return { x, y, w: Math.max(...corners.map((p) => p.x)) - x, h: Math.max(...corners.map((p) => p.y)) - y }
}

/**  the side of an element a connector attaches to  */
export type Side = "top" | "right" | "bottom" | "left"

/**  the outward direction of each side  */
export const SIDE_DIRS: Record<Side, Point> = {
    top: { x: 0, y: -1 }, right: { x: 1, y: 0 }, bottom: { x: 0, y: 1 }, left: { x: -1, y: 0 }
}

/**  one connection site of a preset geometry: its position as fractions
     of the box (default adjustments) and the side it faces  */
export interface Site {
    x: number
    y: number
    side: Side
}

/**  the connection sites of a preset geometry in the order of its
     `cxnLst` (their `idx`), and the site of each side  */
interface SiteSet {
    sites: Site[]
    sides: Record<Side, number>
}

/**  the four sites of a rectangle and its kin: top, left, bottom, right  */
const RECT: SiteSet = {
    sites: [ { x: 0.5, y: 0, side: "top" }, { x: 0, y: 0.5, side: "left" }, { x: 0.5, y: 1, side: "bottom" },
        { x: 1, y: 0.5, side: "right" } ],
    sides: { top: 0, left: 1, bottom: 2, right: 3 }
}

/**  the same four sites in the reverse order of a few presets: right,
     bottom, left, top  */
const RECT_REV: SiteSet = {
    sites: [ { x: 1, y: 0.5, side: "right" }, { x: 0.5, y: 1, side: "bottom" }, { x: 0, y: 0.5, side: "left" },
        { x: 0.5, y: 0, side: "top" } ],
    sides: { right: 0, bottom: 1, left: 2, top: 3 }
}

/**  the inset of an ellipse's diagonal sites (the 45-degree points)  */
const IL = (1 - Math.SQRT1_2) / 2

/**  the eight sites of an ellipse, counter-clockwise from the top  */
const ELLIPSE: SiteSet = {
    sites: [ { x: 0.5, y: 0, side: "top" }, { x: IL, y: IL, side: "top" }, { x: 0, y: 0.5, side: "left" },
        { x: IL, y: 1 - IL, side: "bottom" }, { x: 0.5, y: 1, side: "bottom" }, { x: 1 - IL, y: 1 - IL, side: "bottom" },
        { x: 1, y: 0.5, side: "right" }, { x: 1 - IL, y: IL, side: "top" } ],
    sides: { top: 0, left: 2, bottom: 4, right: 6 }
}

/**  the six sites of an isosceles triangle: apex, the middles of the
     slanted sides, the corners and the middle of the base  */
const TRIANGLE: SiteSet = {
    sites: [ { x: 0.5, y: 0, side: "top" }, { x: 0.25, y: 0.5, side: "left" }, { x: 0, y: 1, side: "bottom" },
        { x: 0.5, y: 1, side: "bottom" }, { x: 1, y: 1, side: "bottom" }, { x: 0.75, y: 0.5, side: "right" } ],
    sides: { top: 0, left: 1, bottom: 3, right: 5 }
}

/**  the sites of the flowchart document: a rectangle whose bottom site
     sits on its wave  */
const DOCUMENT: SiteSet = {
    sites: [ { x: 0.5, y: 0, side: "top" }, { x: 0, y: 0.5, side: "left" }, { x: 0.5, y: 20172 / 21600, side: "bottom" },
        { x: 1, y: 0.5, side: "right" } ],
    sides: RECT.sides
}

/**  the preset geometries pptc glues connectors to, with their sites  */
const SITE_SETS: Record<string, SiteSet> = {
    rect: RECT, roundRect: RECT, round1Rect: RECT, round2SameRect: RECT_REV, snip1Rect: RECT_REV, diamond: RECT, plus: RECT,
    flowChartProcess: RECT, flowChartAlternateProcess: RECT, flowChartDecision: RECT, flowChartTerminator: RECT,
    flowChartPredefinedProcess: RECT, flowChartDocument: DOCUMENT,
    ellipse: ELLIPSE, flowChartConnector: ELLIPSE,
    triangle: TRIANGLE
}

/**  the preset geometries connectors glue to, for messages  */
export const GLUE_PRESETS = Object.keys(SITE_SETS)

/**
 *  The connection sites of a geometry: a shape without a preset
 *  geometry of its own (a placeholder, a picture) is a rectangle.
 *
 *  @param preset - the preset geometry, null when the shape has none
 *  @returns the site set, null for a geometry pptc knows no sites of
 */
const siteSet = (preset: string | null): SiteSet | null =>
    preset === null ? RECT : SITE_SETS[preset] ?? null

/**
 *  Whether pptc knows the connection sites of a geometry.
 *
 *  @param preset - the preset geometry, null when the shape has none
 *  @returns true when connectors can glue to it
 */
export const gluable = (preset: string | null): boolean => siteSet(preset) !== null

/**
 *  The connection site of a side.
 *
 *  @param preset - the preset geometry, null when the shape has none
 *  @param side - the side
 *  @returns the site index (`idx` of `a:stCxn`/`a:endCxn`), null for an
 *           unknown geometry
 */
export const siteIndex = (preset: string | null, side: Side): number | null =>
    siteSet(preset)?.sides[side] ?? null

/**
 *  A connection site by its index.
 *
 *  @param preset - the preset geometry, null when the shape has none
 *  @param idx - the site index
 *  @returns the site, null when the geometry has no such site
 */
export const siteAt = (preset: string | null, idx: number): Site | null =>
    siteSet(preset)?.sites[idx] ?? null

/**
 *  The side a site index stands for, when it is the site of a side.
 *
 *  @param preset - the preset geometry, null when the shape has none
 *  @param idx - the site index
 *  @returns the side, null for another site or an unknown geometry
 */
export const sideOfSite = (preset: string | null, idx: number): Side | null => {
    const set = siteSet(preset)
    return set === null ? null : (Object.keys(set.sides) as Side[]).find((side) => set.sides[side] === idx) ?? null
}

/**
 *  The side facing another point: the dominant axis between the centers.
 *
 *  @param from - the center of the element
 *  @param to - the point it faces
 *  @returns the side
 */
export const facingSide = (from: Point, to: Point): Side => {
    const dx = to.x - from.x
    const dy = to.y - from.y
    if (Math.abs(dx) >= Math.abs(dy))
        return dx >= 0 ? "right" : "left"
    return dy >= 0 ? "bottom" : "top"
}

/**  the path of a connector  */
export type Route = "straight" | "elbow" | "curved"

/**  the route of a connector preset geometry, null for another one  */
export const routeOf = (preset: string | null): Route | null => {
    if (preset === null)
        return null
    if (/^straightConnector\d$/.test(preset))
        return "straight"
    if (/^bentConnector\d$/.test(preset))
        return "elbow"
    return /^curvedConnector\d$/.test(preset) ? "curved" : null
}

/**  one end of a connector to route: its point, the outward direction
     of the site it is glued to (null: a free end) and the bounds of the
     element it is glued to (absent: a free end) -- an elbow's detour
     runs around it  */
export interface RouteEnd {
    point: Point
    dir: Point | null
    box?: { x: number, y: number, w: number, h: number }
}

/**  A routed connector: its preset geometry, the box in its parent's
     coordinates (before rotation), the rotation (0 or 90 degrees) and the
     flips, and the adjustments of a path of three or more segments
     (`adj1`, `adj2`, ...: 1/100000 of the box's width or height, as
     the preset reads them; none for one or two segments).  */
export interface ConnectorGeometry {
    prst: string
    x: number
    y: number
    w: number
    h: number
    rot: 0 | 90
    flipH: boolean
    flipV: boolean
    adj: number[]
}

/**  whether a direction runs rather horizontally  */
const horizontal = (d: Point): boolean => Math.abs(d.x) >= Math.abs(d.y)

/**  bounds by their edges  */
interface Bounds {
    x0: number
    y0: number
    x1: number
    y1: number
}

/**  whether a path of segments along the axes runs through the inside
     of bounds -- along or onto an edge does not count, nor less than
     `eps` inside  */
const crosses = (path: Point[], b: Bounds, eps: number): boolean => path.slice(1).some((q, i) => {
    const p = path[i] as Point
    const inside = (v: number, lo: number, hi: number): boolean => v > lo + eps && v < hi - eps
    const overlap = (u: number, v: number, lo: number, hi: number): boolean => Math.min(Math.max(u, v), hi) - Math.max(Math.min(u, v), lo) > eps
    return p.y === q.y ? inside(p.y, b.y0, b.y1) && overlap(p.x, q.x, b.x0, b.x1) : inside(p.x, b.x0, b.x1) && overlap(p.y, q.y, b.y0, b.y1)
})

/**
 *  The adjustments of an elbow of four or five segments
 *  (`bentConnector4`, `bentConnector5`) that run around the boxes of its
 *  ends: as given when its path runs through neither, else its nearest
 *  detour that does -- each segment the adjustments place where it is,
 *  beyond both boxes by `margin` on either side or halfway in a gap of
 *  two margins between them: the fewest segments moved, then the least
 *  way (a tie: the lesser place); where none runs clear, the same with
 *  half, a quarter and an eighth of the margin (boxes closer than two
 *  margins); the stubs out of the start and into the end run the ways
 *  the sides face; as given (the same array) when no detour runs clear.
 *
 *  @param prst - the preset (`bentConnector4` or `bentConnector5`)
 *  @param w - the box's width (the end's x in it)
 *  @param h - the box's height (the end's y in it)
 *  @param adj - the adjustments (1/100000 of the box's width or height)
 *  @param boxes - the bounds of the ends' elements in the box
 *  @param margin - how far a detour runs beyond the boxes
 *  @param out - the way the first segment runs along the box's x axis
 *               (+1: toward the end)
 *  @param into - the way the last segment's start lies off the end
 *                along the axis that segment runs on (+1: beyond it)
 *  @returns the adjustments
 */
const detour = (prst: string, w: number, h: number, adj: number[], boxes: Bounds[], margin: number, out: number, into: number): number[] => {
    /*  the corners by the segments' places: x, y (, x) alternately  */
    const five = prst === "bentConnector5"
    const along = (k: number): number => k % 2 === 0 ? w : h
    const corners = (v: number[]): Point[] => five
        ? [ { x: 0, y: 0 }, { x: v[0] as number, y: 0 }, { x: v[0] as number, y: v[1] as number }, { x: v[2] as number, y: v[1] as number },
            { x: v[2] as number, y: h }, { x: w, y: h } ]
        : [ { x: 0, y: 0 }, { x: v[0] as number, y: 0 }, { x: v[0] as number, y: v[1] as number }, { x: w, y: v[1] as number }, { x: w, y: h } ]
    const eps = margin / 1000
    const given = adj.map((a, k) => a / 100000 * along(k))

    /*  clear of the boxes, out of the start and into the end the ways
        the sides face -- not the ways the given adjustments run: on an
        axis of no extent they run no way; no detour where an adjustment
        is no fraction of the box (one reaching beyond a box of no
        extent: routeConnector widens it first)  */
    const last = adj.length - 1
    const clear = (v: number[]): boolean => Math.sign(v[0] as number) === out
        && Math.sign((v[last] as number) - along(last)) === into
        && !boxes.some((b) => crosses(corners(v), b, eps))
    if (boxes.length === 0 || !given.every(Number.isFinite) || clear(given))
        return adj

    /*  each segment where it is, beyond both boxes or halfway in the gap
        between them (two clearances wide at least), the nearer place
        first; the combinations by how many segments move, then how far;
        a clearance of the margin first, less where it finds none  */
    const cost = (v: number[]): [ number, number ] => [ v.filter((p, k) => p !== given[k]).length,
        v.reduce((sum, p, k) => sum + Math.abs(p - (given[k] as number)), 0) ]
    for (const room of [ margin, margin / 2, margin / 4, margin / 8 ]) {
        const places = given.map((v, k) => {
            const spans = boxes.map((b) => k % 2 === 0 ? [ b.x0, b.x1 ] as const : [ b.y0, b.y1 ] as const)
            const [ p, q ] = spans
            const gap = p === undefined || q === undefined ? [] : q[0] - p[1] >= 2 * room ? [ (p[1] + q[0]) / 2 ]
                : p[0] - q[1] >= 2 * room ? [ (q[1] + p[0]) / 2 ] : []
            const around = [ ...gap, Math.min(...spans.map((r) => r[0])) - room, Math.max(...spans.map((r) => r[1])) + room ]
            return [ v, ...around.filter((a) => a !== v).sort((a, b) => Math.abs(a - v) - Math.abs(b - v) || a - b) ]
        })
        let combos: number[][] = [ [] ]
        for (const options of places)
            combos = combos.flatMap((c) => options.map((o) => [ ...c, o ]))
        const best = combos.map((v) => ({ v, c: cost(v) })).filter(({ v }) => clear(v))
            .sort((a, b) => a.c[0] - b.c[0] || a.c[1] - b.c[1])[0]
        if (best !== undefined)
            return best.v.map((p, k) => Math.round(p / along(k) * 100000))
    }
    return adj
}

/**  the least extent of a connector's box an adjustment reaching beyond
     it is a fraction of, as a share of the margin: 1 pt for the quarter
     inch pptc routes with  */
const LEAST = 1 / 18

/**  the range of an adjustment PowerPoint reads: a 32-bit integer  */
const ADJ_MIN = -2147483648
const ADJ_MAX = 2147483647

/**  route a connector in its box between the ends as they lie (see
     routeConnector)  */
const routeBox = (route: Route, from: RouteEnd, to: RouteEnd, margin: number): ConnectorGeometry => {
    const dx = to.point.x - from.point.x
    const dy = to.point.y - from.point.y
    const straight = { x: Math.min(from.point.x, to.point.x), y: Math.min(from.point.y, to.point.y), w: Math.abs(dx), h: Math.abs(dy),
        rot: 0 as const, flipH: dx < 0, flipV: dy < 0 }
    if (route === "straight")
        return { prst: "straightConnector1", ...straight, adj: [] }
    const startH = from.dir !== null ? horizontal(from.dir) : to.dir !== null ? horizontal(to.dir) : Math.abs(dx) >= Math.abs(dy)
    const endH = to.dir !== null ? horizontal(to.dir) : startH
    const family = route === "elbow" ? "bentConnector" : "curvedConnector"

    /*  a vertical start: the box turned by 90 degrees about the middle of
        the ends, its x axis running down  */
    const box = startH ? straight : { x: (from.point.x + to.point.x - Math.abs(dy)) / 2, y: (from.point.y + to.point.y - Math.abs(dx)) / 2,
        w: Math.abs(dy), h: Math.abs(dx), rot: 90 as const, flipH: dy < 0, flipV: dx > 0 }
    const sign = (v: number): number => v < 0 ? -1 : 1

    /*  an elbow in its box (the start at its top-left, the end at its
        bottom-right): where the start side faces along the box's x axis
        (+1: toward the end) and the end side along the axis it lies on
        (+1: away from the start)  */
    const xf = { ...box, rot: box.rot as number }
    const at = (p: Point): Point => localToParent(xf, p)
    const axis = (p: Point): Point => ({ x: at(p).x - at({ x: 0, y: 0 }).x, y: at(p).y - at({ x: 0, y: 0 }).y })
    const facing = (d: Point | null, of: Point, none: number): number => d === null ? none : sign(d.x * of.x + d.y * of.y)
    const out = facing(from.dir, axis({ x: 1, y: 0 }), 1)
    const into = facing(to.dir, axis(startH === endH ? { x: 1, y: 0 } : { x: 0, y: 1 }), -1)
    const frac = (v: number): number => Math.round(v * 100000)
    const routed = (prst: string, adj: number[]): ConnectorGeometry => ({ prst, ...box, adj })

    /*  the ends' elements in the box (before its flips and rotation)  */
    const bounds = (): Bounds[] => [ from.box, to.box ].flatMap((b) => {
        if (b === undefined)
            return []
        const corners = [ { x: b.x, y: b.y }, { x: b.x + b.w, y: b.y }, { x: b.x, y: b.y + b.h }, { x: b.x + b.w, y: b.y + b.h } ]
            .map((p) => unorient(xf, p)).map((p) => ({ x: p.x - xf.x, y: p.y - xf.y }))
        return [ { x0: Math.min(...corners.map((p) => p.x)), y0: Math.min(...corners.map((p) => p.y)),
            x1: Math.max(...corners.map((p) => p.x)), y1: Math.max(...corners.map((p) => p.y)) } ]
    })
    if (startH !== endH) {
        if (route !== "elbow" || (out > 0 && into < 0))
            return routed(`${family}2`, [])
        /*  a stub out of the start (back along its side), down or beyond
            the end, across to it, into its side -- around the ends'
            elements  */
        return routed("bentConnector4", detour("bentConnector4", box.w, box.h,
            [ frac(out > 0 ? 0.5 : -margin / box.w), frac(into > 0 ? 1 + margin / box.h : 0.5) ], bounds(), margin, out, into))
    }
    if (route === "elbow" && out < 0 && into > 0)
        return routed("bentConnector5", detour("bentConnector5", box.w, box.h,
            [ frac(-margin / box.w), 50000, frac(1 + margin / box.w) ], bounds(), margin, out, into))
    const mid = out !== into ? 0.5 : out > 0 ? 1 + margin / box.w : -margin / box.w
    if (route === "elbow" && out === into) {
        /*  sides facing the same way: beyond both ends, around their
            elements by five segments where the path would cross one  */
        const loop = [ frac(mid), 50000, frac(mid) ]
        const around = detour("bentConnector5", box.w, box.h, loop, bounds(), margin, out, into)
        if (around !== loop)
            return routed("bentConnector5", around)
    }
    return routed(`${family}3`, [ frac(mid) ])
}

/**
 *  Route a connector between two ends. The preset connector geometries
 *  run from the top-left to the bottom-right of their box, the first
 *  segment along its x axis: a straight connector takes the box between
 *  the ends (flipped where an end lies left of or above the other); an
 *  elbow or curved one leaves its start along the side's axis -- rotated
 *  by 90 degrees for a vertical start --, with three segments
 *  (`bentConnector3`, `curvedConnector3`) when both ends lie on one axis:
 *  the middle one halfway between them, or beyond both by `margin` when
 *  they face the same way; two (`bentConnector2`, `curvedConnector2`)
 *  when the end lies on the other axis. A free end follows the start's
 *  axis. An elbow whose start side (or end side) faces away from the
 *  other end leaves (or enters) it by a stub of `margin` first: four or
 *  five segments (`bentConnector4`, `bentConnector5`), the segments run
 *  around the ends' elements (`box`) where they would cross one -- as an
 *  elbow beyond ends facing the same way does, by five segments. An
 *  adjustment reaching beyond the box is a fraction of its width or
 *  height: where that is less than the least extent (1/18 of the margin,
 *  whole units -- ends aligned or nearly so), the end moves along that
 *  axis to lie the least extent from the start -- away from its element
 *  where its side faces along that axis, else the way it lies (aligned:
 *  the positive way) -- and the adjustments are fractions of that
 *  extent; so does an elbow of four or five segments whose box has no
 *  extent on an axis (ends exactly aligned across the axes of their
 *  sides): its stubs and detours need room on both axes. No adjustment
 *  leaves the range of a 32-bit integer.
 *
 *  @param route - the path
 *  @param from - the start
 *  @param to - the end
 *  @param margin - how far a path facing the same way at both ends runs
 *                  beyond them
 *  @returns the connector geometry
 */
export const routeConnector = (route: Route, from: RouteEnd, to: RouteEnd, margin: number): ConnectorGeometry => {
    const least = Math.max(1, Math.round(margin * LEAST))
    let end = to
    let geo = routeBox(route, from, end, margin)
    for (let pass = 0; pass < 2; pass++) {
        /*  the axes of the box (x: 0, y: 1) thinner than the least extent
            that an adjustment on them needs room on: one not within the
            box (reaching beyond it, or no number: a fraction of no
            extent); any of four or five segments on an axis of no extent
            -- their stubs and detours run off the start or end there, a
            fraction of none places them nowhere  */
        const adj = geo.adj
        const many = /^bentConnector[45]$/.test(geo.prst)
        const thin = [ geo.w, geo.h ].map((ext, a) => ext < least
            && adj.some((v, i) => (i === 1) === (a === 1) && (many && ext === 0 || !(v >= 0 && v <= 100000))))
        if (!thin.includes(true))
            break
        const point = { ...end.point }
        thin.forEach((t, a) => {
            if (!t)
                return
            /*  the slide's axis of the box's: turned for a vertical start  */
            const k = (a === 0) === (geo.rot === 0) ? "x" : "y"
            const away = to.dir === null || horizontal(to.dir) !== (k === "x") ? 0 : Math.sign(to.dir[k])
            point[k] = from.point[k] + (away !== 0 ? away : point[k] < from.point[k] ? -1 : 1) * least
        })
        end = { ...end, point }
        geo = routeBox(route, from, end, margin)
    }

    /*  within a 32-bit integer, and a number: the passes leave no axis
        of no extent an adjustment lies on -- should one remain, the
        preset's default rather than "NaN"  */
    return { ...geo, adj: geo.adj.map((a) => Number.isNaN(a) ? 50000 : Math.min(ADJ_MAX, Math.max(ADJ_MIN, a))) }
}

/**
 *  The start and end point of a connector as its geometry draws them:
 *  the box's top-left and bottom-right corner, flipped and rotated.
 *
 *  @param xf - the connector's transform
 *  @returns its ends in the parent's coordinates
 */
export const connectorEnds = (xf: Xfrm): { from: Point, to: Point } => ({
    from: localToParent(xf, { x: 0, y: 0 }),
    to: localToParent(xf, { x: xf.w, y: xf.h })
})

/**  the default adjustments of the elbow connector presets (1/100000 of
     the box's width or height)  */
const BENT_ADJ = 50000

/**
 *  The path a straight or elbow connector draws, from its start to its
 *  end: the corners of its preset geometry (`straightConnector1`,
 *  `bentConnector2` to `bentConnector5` with their adjustments, as
 *  ECMA-376 Part 1, 20.1.9 defines them), flipped and rotated.
 *
 *  @param xf - the connector's transform
 *  @param prst - its preset geometry
 *  @param adj - its adjustments `adj1`, `adj2`, `adj3` (absent: the
 *               preset's default)
 *  @returns the points in the parent's coordinates, null for another
 *           geometry (a curved connector)
 */
export const connectorPath = (xf: Xfrm, prst: string, adj: (number | undefined)[]): Point[] | null => {
    const { w, h } = xf
    const a = (i: number, of: number): number => of * (adj[i] ?? BENT_ADJ) / 100000
    let local: Point[]
    switch (prst) {
        case "line":
        case "straightConnector1":
            local = [ { x: 0, y: 0 }, { x: w, y: h } ]
            break
        case "bentConnector2":
            local = [ { x: 0, y: 0 }, { x: w, y: 0 }, { x: w, y: h } ]
            break
        case "bentConnector3":
            local = [ { x: 0, y: 0 }, { x: a(0, w), y: 0 }, { x: a(0, w), y: h }, { x: w, y: h } ]
            break
        case "bentConnector4":
            local = [ { x: 0, y: 0 }, { x: a(0, w), y: 0 }, { x: a(0, w), y: a(1, h) }, { x: w, y: a(1, h) }, { x: w, y: h } ]
            break
        case "bentConnector5":
            local = [ { x: 0, y: 0 }, { x: a(0, w), y: 0 }, { x: a(0, w), y: a(1, h) }, { x: a(2, w), y: a(1, h) }, { x: a(2, w), y: h },
                { x: w, y: h } ]
            break
        default:
            return null
    }
    return local.map((p) => localToParent(xf, p))
}

/**
 *  The path a curved connector draws, from its start to its end: the
 *  cubic Bézier curves of `curvedConnector2` and `curvedConnector3` (with
 *  its adjustment) as ECMA-376 Part 1 (presetShapeDefinitions) defines
 *  them -- the presets pptc routes --, flipped and rotated: the transform
 *  is affine, so the curves keep their control points.
 *
 *  @param xf - the connector's transform
 *  @param prst - its preset geometry
 *  @param adj - its adjustments `adj1` (absent: the preset's default)
 *  @returns the start and the curves (two control points and the end
 *           each) in the parent's coordinates, null for another geometry
 */
export const connectorCurve = (xf: Xfrm, prst: string, adj: (number | undefined)[]): { start: Point, curves: [ Point, Point, Point ][] } | null => {
    const { w, h } = xf
    const at = (x: number, y: number): Point => localToParent(xf, { x, y })
    if (prst === "curvedConnector2")
        return { start: at(0, 0), curves: [ [ at(w / 2, 0), at(w, h / 2), at(w, h) ] ] }
    if (prst !== "curvedConnector3")
        return null
    const x2 = w * (adj[0] ?? BENT_ADJ) / 100000
    const x1 = x2 / 2
    const x3 = (w + x2) / 2
    return { start: at(0, 0), curves: [ [ at(x1, 0), at(x2, h / 4), at(x2, h / 2) ], [ at(x2, h * 3 / 4), at(x3, h), at(w, h) ] ] }
}

/**  how a text lies in its frame: its paragraphs, its font size (pt),
     its vertical anchoring, its alignment (null: unknown or mixed) and
     its inner margins (left, top, right, bottom; the caller's units)  */
export interface TextLayout {
    lines: string[]
    sizePt: number
    anchor: "top" | "middle" | "bottom"
    align: "left" | "center" | "right" | null
    inset: [ number, number, number, number ]
}

/**  the width of a character and the height of a line in em -- on the
     generous side: the estimated text rather larger than it shows  */
const CHAR_EM = 0.6
const LINE_EM = 1.2

/**
 *  The box a text takes in its frame, estimated: its paragraphs wrap at
 *  the frame's inner width (a character 0.6 em wide), each line 1.2 em
 *  high, the block placed by the anchoring and the alignment -- an
 *  unknown alignment takes the whole inner width --, never beyond the
 *  inner frame.
 *
 *  @param frame - the frame (unrotated)
 *  @param text - how the text lies in it
 *  @param perPt - the caller's units per point (12700 in EMU, 1/72 in
 *                 inches)
 *  @returns the box, null for a text without a visible character
 */
export const textBox = (frame: { x: number, y: number, w: number, h: number }, text: TextLayout,
    perPt: number): { x: number, y: number, w: number, h: number } | null => {
    if (text.lines.every((line) => line.trim() === ""))
        return null
    const [ l, t, r, b ] = text.inset
    const inner = { x: frame.x + l, y: frame.y + t, w: Math.max(0, frame.w - l - r), h: Math.max(0, frame.h - t - b) }
    const em = text.sizePt * perPt
    const widths = text.lines.map((line) => line.length * CHAR_EM * em)
    const rows = widths.reduce((n, w) => n + Math.max(1, Math.ceil(w / Math.max(inner.w, em))), 0)
    const w = text.align === null ? inner.w : Math.min(inner.w, Math.max(...widths))
    const h = Math.min(inner.h, rows * LINE_EM * em)
    return {
        x: inner.x + (text.align === "center" ? (inner.w - w) / 2 : text.align === "right" ? inner.w - w : 0),
        y: inner.y + (text.anchor === "middle" ? (inner.h - h) / 2 : text.anchor === "bottom" ? inner.h - h : 0),
        w, h
    }
}
