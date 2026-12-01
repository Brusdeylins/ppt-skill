/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/lint: capacity linting of planned text content and the placement
**  of planned elements (overlap, template guides). Warnings are computed
**  during the plan phase against the same geometry model `tpl describe`
**  uses; --strict escalates them to a hard failure (exit 7).
*/

import type { Frame, Placeholder, TemplateInfo } from "./model.js"
import type { RichText } from "../schema/payloads.js"
import { estimateUsedLines } from "./describe/capacity.js"

/**  default font-size floor in pt for the readability lint (`--min-font-pt`);
     a pure legibility backstop -- everything ABOVE it derives from the
     template, never from constants (see content-rules.md)  */
export const DEFAULT_MIN_FONT_PT = 8

/**  a slide address as it appears on every lint finding  */
export type SlideAddr = { id: number | null, index: number, title: string | null }

/**  One lint finding, rendered into the envelope's `warnings` array.  */
export interface LintWarning {
    /**  stable warning code  */
    code: "W_TEXT_OVERFLOW" | "W_ELEMENT_OVERLAP" | "W_FONT_TOO_SMALL" | "W_REPAIRED" | "W_INPUT_DEFECT"
        | "W_REPLACE_SKIPPED" | "W_OFF_GUIDE" | "W_OFF_SLIDE" | "W_CHART_WORKBOOK" | "W_CONNECTOR_UNGLUED" | "W_CONNECTOR_UNROUTED"
        | "W_ANIM_STATIC" | "W_ANIM_DROPPED" | "W_MORPH_UNMATCHED" | "W_MORPH_HIDDEN"
    /**  slide address the finding refers to  */
    slide: SlideAddr
    /**  placeholder idx the finding refers to (overflow, font-too-small)  */
    placeholder?: number
    /**  estimated display lines of the planned content (overflow)  */
    estimatedLines?: number
    /**  estimated line capacity of the box (overflow)  */
    maxLines?: number
    /**  name of the added element (overlap, font-too-small), of the
         element an exit effect hides or an explainer moves (anim-static),
         of the element whose effects on parts it lost go (anim-dropped),
         of the element without a Morph partner (morph-unmatched)  */
    element?: string
    /**  name of the covered shape or placeholder (overlap, anim-static)  */
    covers?: string
    /**  kind of content the engine dropped from a slide no op touched,
         e.g. "image" or "image inside diagramData" (content lost)  */
    lost?: string
    /**  smallest explicit run/element font size found, in pt (font-too-small)  */
    fontPt?: number
    /**  the configured font-size floor in pt (font-too-small)  */
    minPt?: number
    /**  the edges off the template's grid, each with the guide or
         content-area edge to snap it to, in inches (off-guide)  */
    edges?: GuideEdge[]
    /**  human-readable summary  */
    message: string
}

/**  a geometry obstacle a new element must not cover  */
export interface Obstacle {
    /**  display name of the existing shape/placeholder  */
    name: string
    /**  geometry in inches  */
    frame: Frame
}

/**  one element edge off the template's grid (inches)  */
export interface GuideEdge {
    /**  which edge of the element's frame  */
    edge: "left" | "right" | "top" | "bottom"
    /**  where the edge lies  */
    at: number
    /**  the guide or content-area edge to snap it to  */
    snapTo: number
    /**  true when the edge lies outside the content area  */
    outside: boolean
}

/**  the template's grid the guide lint checks element frames against  */
export interface GuideGrid {
    /**  x positions of the vertical guides and of the content area's
         left and right edges, sorted  */
    vertical: number[]
    /**  y positions of the horizontal guides and of the content area's
         top and bottom edges, sorted  */
    horizontal: number[]
    /**  the guide-aligned content area, null when there is none  */
    contentArea: Frame | null
    /**  slide size in inches  */
    slide: { w: number, h: number }
}

/**  an edge closer than this to a guide counts as on it (inches)  */
const GUIDE_TOLERANCE = 0.02
/**  an edge closer than this to a guide but not on it is a near miss  */
const GUIDE_SNAP = 0.25

/**
 *  The grid of a template for the guide lint: its master's drawing
 *  guides and content area. Null for a template without guides -- the
 *  content area alone (a body placeholder) is no grid to snap to.
 *
 *  @param info - the template info of the deck
 *  @returns the grid, null without guides
 */
export const guideGrid = (info: TemplateInfo): GuideGrid | null => {
    if (info.guides === undefined)
        return null
    const ca = info.contentArea ?? null
    const lines = (guides: number[], from: number | null, to: number | null): number[] =>
        Array.from(new Set([ ...guides, ...(from === null || to === null ? [] : [ from, to ]) ]
            .map((v) => Math.round(v * 100) / 100))).sort((a, b) => a - b)
    return {
        vertical: lines(info.guides.vertical, ca?.x ?? null, ca === null ? null : ca.x + ca.w),
        horizontal: lines(info.guides.horizontal, ca?.y ?? null, ca === null ? null : ca.y + ca.h),
        contentArea: ca,
        slide: info.slideSize
    }
}

/**  the band between two adjacent horizontal guides above or below the
     content area that holds a frame from top to bottom (a source line, a
     note, a kicker), null when it lies in none  */
const guideBand = (top: number, bottom: number | null, grid: GuideGrid): [ number, number ] | null => {
    const ca = grid.contentArea
    if (ca === null || bottom === null)
        return null
    const lines = grid.horizontal
    for (let i = 0; i + 1 < lines.length; i++) {
        const lo = lines[i] as number
        const hi = lines[i + 1] as number
        const outside = hi <= ca.y + GUIDE_TOLERANCE || lo >= ca.y + ca.h - GUIDE_TOLERANCE
        if (outside && top >= lo - GUIDE_TOLERANCE && bottom <= hi + GUIDE_TOLERANCE)
            return [ lo, hi ]
    }
    return null
}

/**
 *  Check an element's frame against the template's guides: every edge
 *  must lie inside the content area -- or the element completely inside
 *  a band between two adjacent horizontal guides above or below it (a
 *  source line, a note: its top and bottom only checked against the
 *  band) --, and an edge near but not on a content-area edge is a
 *  misplacement. Inner guides divide the content area: columns sit
 *  around them with gutters, so they are no near-miss targets; without a
 *  content area the outermost guides take its place. An edge whose
 *  opposite edge already lies on the
 *  target is never snapped to it (that would collapse a narrow element).
 *  An element placed at a slide edge (full-bleed) is exempt; the callers
 *  exempt elements at the back, lines, connectors and prompt boxes. A
 *  textbox whose box edge lies on the guide passes whatever its inner
 *  margin.
 *
 *  @param name - display name of the element
 *  @param frame - its frame in inches (an auto-height table without `h`)
 *  @param grid - the template's grid
 *  @param slide - slide address for the report
 *  @returns a warning naming every edge off the grid, otherwise null
 */
export const lintGuides = (
    name: string,
    frame: { x: number, y: number, w?: number | undefined, h?: number | undefined },
    grid: GuideGrid,
    slide: SlideAddr
): LintWarning | null => {
    const right = frame.w === undefined ? null : frame.x + frame.w
    const bottom = frame.h === undefined ? null : frame.y + frame.h
    if (frame.x <= GUIDE_TOLERANCE || frame.y <= GUIDE_TOLERANCE
        || (right !== null && right >= grid.slide.w - GUIDE_TOLERANCE)
        || (bottom !== null && bottom >= grid.slide.h - GUIDE_TOLERANCE))
        return null
    const ca = grid.contentArea
    const outer = (lines: number[], from: number | null, to: number | null): number[] =>
        from !== null && to !== null ? [ from, to ]
            : lines.length === 0 ? [] : [ lines[0] as number, lines[lines.length - 1] as number ]
    const band = guideBand(frame.y, bottom, grid)
    const vertical = outer(grid.vertical, ca?.x ?? null, ca === null ? null : ca.x + ca.w)
    const horizontal = band !== null ? [] : outer(grid.horizontal, ca?.y ?? null, ca === null ? null : ca.y + ca.h)
    const ceiling = band?.[0] ?? ca?.y ?? null
    const floor = band?.[1] ?? (ca === null ? null : ca.y + ca.h)
    const checks: [ GuideEdge["edge"], number | null, number[], number | null, number | null, number | null ][] = [
        [ "left", frame.x, vertical, ca?.x ?? null, null, right ],
        [ "right", right, vertical, null, ca === null ? null : ca.x + ca.w, frame.x ],
        [ "top", frame.y, horizontal, ceiling, null, bottom ],
        [ "bottom", bottom, horizontal, null, floor, frame.y ]
    ]
    const round = (v: number): number => Math.round(v * 100) / 100
    const edges: GuideEdge[] = []
    for (const [ edge, at, lines, min, max, opposite ] of checks) {
        if (at === null)
            continue
        if (min !== null && at < min - GUIDE_TOLERANCE)
            edges.push({ edge, at: round(at), snapTo: round(min), outside: true })
        else if (max !== null && at > max + GUIDE_TOLERANCE)
            edges.push({ edge, at: round(at), snapTo: round(max), outside: true })
        else {
            const near = lines.reduce<number | null>((best, v) =>
                best === null || Math.abs(v - at) < Math.abs(best - at) ? v : best, null)
            const d = near === null ? Infinity : Math.abs(near - at)
            if (near !== null && d > GUIDE_TOLERANCE && d < GUIDE_SNAP
                && (opposite === null || Math.abs(opposite - near) > GUIDE_TOLERANCE))
                edges.push({ edge, at: round(at), snapTo: round(near), outside: false })
        }
    }
    /*  a narrow element: the two edges of an axis never snap onto one
        line (it would vanish) -- an edge leaving the content area says
        where the element goes, else the nearer edge  */
    for (const [ a, b ] of [ [ "left", "right" ], [ "top", "bottom" ] ]) {
        const first = edges.find((e) => e.edge === a)
        const second = edges.find((e) => e.edge === b)
        if (first === undefined || second === undefined || first.snapTo !== second.snapTo)
            continue
        const off = (e: GuideEdge): number => (e.outside ? -1 : Math.abs(e.at - e.snapTo))
        edges.splice(edges.indexOf(off(second) < off(first) ? first : second), 1)
    }
    if (edges.length === 0)
        return null
    return {
        code: "W_OFF_GUIDE",
        slide,
        element: name,
        edges,
        message: `element '${name}' is off the template's guides: `
            + edges.map((e) => `${e.edge} edge at ${e.at}" ${e.outside ? "leaves the content area" : "is near a guide"}`
                + ` -- snap it to ${e.snapTo}"`).join("; ")
    }
}

/**
 *  Check that an element a table edit resized (rows or columns added)
 *  stays on the slide.
 *
 *  @param name - display name of the element
 *  @param frame - its new frame in inches
 *  @param slideSize - the slide size in inches
 *  @param slide - slide address for the report
 *  @returns a warning naming how far it leaves the slide, otherwise null
 */
export const lintSlideBounds = (name: string, frame: Frame, slideSize: { w: number, h: number },
    slide: SlideAddr): LintWarning | null => {
    const round = (v: number): number => Math.round(v * 100) / 100
    const beyond = [
        frame.x + frame.w > slideSize.w + GUIDE_TOLERANCE
            ? `its right edge at ${round(frame.x + frame.w)}" passes the slide's width (${slideSize.w}")` : null,
        frame.y + frame.h > slideSize.h + GUIDE_TOLERANCE
            ? `its bottom edge at ${round(frame.y + frame.h)}" passes the slide's height (${slideSize.h}")` : null
    ].filter((m): m is string => m !== null)
    return beyond.length === 0 ? null : {
        code: "W_OFF_SLIDE",
        slide,
        element: name,
        message: `element '${name}' leaves the slide: ${beyond.join(", ")} -- narrow its columns, `
            + "remove rows or columns, or move it (el.set frame)"
    }
}

/**  intersection area of two frames, 0 when disjoint  */
const intersectionArea = (a: Frame, b: Frame): number => {
    const w = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x)
    const h = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y)
    return w > 0 && h > 0 ? w * h : 0
}

/**
 *  Check a new element's frame against existing text-bearing shapes.
 *  Picture placeholders are NOT obstacles (prompt boxes overlay them by
 *  design); the caller filters them out and exempts prompt boxes.
 *
 *  @param name - display name of the element about to be added
 *  @param frame - the element's geometry in inches
 *  @param obstacles - text-bearing shapes/placeholders on the slide
 *  @param slide - slide address for the report
 *  @returns a warning for the first covered obstacle, otherwise null
 */
export const lintElementOverlap = (
    name: string,
    frame: Frame,
    obstacles: Obstacle[],
    slide: SlideAddr
): LintWarning | null => {
    for (const o of obstacles) {
        const area = intersectionArea(frame, o.frame)
        if (area > 0.05) {
            return {
                code: "W_ELEMENT_OVERLAP",
                slide,
                element: name,
                covers: o.name,
                message: `element '${name}' covers '${o.name}' by ~${area.toFixed(1)} in² -- reposition it`
            }
        }
    }
    return null
}

/**
 *  Flatten rich text content into plain paragraph strings.
 *
 *  @param text - plain string or paragraph list
 *  @returns one plain string per paragraph
 */
export const richTextToPlain = (text: RichText): string[] => {
    if (typeof text === "string")
        return text.split("\n")
    return text.map((p) => p.text ?? (p.runs ?? []).map((r) => r.text).join(""))
}

/**
 *  Collect every explicitly set font size (pt) that rich text will RENDER --
 *  per-run `size`, else the paragraph's `size` (the writer gives a run the
 *  paragraph's character fields it does not set itself, a paragraph
 *  without runs one run of them). A plain string sets none (inherits
 *  template sizes) and yields an empty list.
 *
 *  @param text - plain string or paragraph list
 *  @returns the effective explicit sizes in pt, in document order (may be empty)
 */
export const richTextSizes = (text: RichText): number[] => {
    if (typeof text === "string")
        return []
    const sizes: number[] = []
    for (const p of text) {
        if (p.runs === undefined) {
            if (p.size !== undefined)
                sizes.push(p.size)
        }
        else
            for (const r of p.runs)
                if ((r.size ?? p.size) !== undefined)
                    sizes.push(r.size ?? p.size as number)
    }
    return sizes
}

/**
 *  Check planned text content against a placeholder's capacity.
 *
 *  @param text - the content about to be written
 *  @param ph - the target placeholder (with capacity model)
 *  @param slide - slide address for the report
 *  @param columns - the text columns of the placeholder (`numCol`) and
 *                   the gap between them in inches: the box holds that
 *                   many columns of lines, each as wide as a column
 *  @returns a warning when the estimate exceeds the capacity, otherwise null
 */
export const lintPlaceholderText = (
    text: RichText,
    ph: Placeholder,
    slide: SlideAddr,
    columns: { count: number, gap: number } = { count: 1, gap: 0 }
): LintWarning | null => {
    if (ph.capacity === null)
        return null
    /*  a paragraph with an explicit font size takes lines of its size: its
        lines measured in the placeholder's lines (wider glyphs, taller
        lines); a vertical tab is a line break inside the paragraph: a line
        of its own  */
    const capacity = columnCapacity(ph, columns)
    const base = capacity.fontSizePt
    const plain = richTextToPlain(text)
    const sizes = typeof text === "string" ? plain.map(() => base) : text.map((p) =>
        p.runs === undefined || p.runs.length === 0 ? p.size ?? base : Math.max(...p.runs.map((r) => r.size ?? p.size ?? base)))
    const used = Math.ceil(plain.reduce((sum, para, i) => {
        const scale = (sizes[i] ?? base) / base
        const lines = para.split("\v")
        return sum + (scale === 1 ? estimateUsedLines(lines, capacity)
            : estimateUsedLines(lines, { ...capacity, charsPerLine: Math.max(1, capacity.charsPerLine / scale) }) * scale)
    }, 0) - 1e-9)
    if (used <= capacity.lines)
        return null
    return {
        code: "W_TEXT_OVERFLOW",
        slide,
        placeholder: ph.idx,
        estimatedLines: used,
        maxLines: capacity.lines,
        message: `text needs ~${used} lines but placeholder ${ph.idx} fits ~${capacity.lines}`
            + (columns.count > 1 ? ` (${columns.count} columns of ~${capacity.lines / columns.count})` : "")
    }
}

/**  the capacity of a placeholder set in columns: as many columns of
     lines, each line as many characters as a column's width holds  */
const columnCapacity = (ph: Placeholder, columns: { count: number, gap: number }): NonNullable<Placeholder["capacity"]> => {
    const capacity = ph.capacity as NonNullable<Placeholder["capacity"]>
    if (columns.count <= 1)
        return capacity
    const inner = ph.frame === null ? null : Math.max(ph.frame.w - 0.2, 0.1)
    const share = inner === null ? 1 / columns.count : Math.max(0, inner - columns.gap * (columns.count - 1)) / columns.count / inner
    return { ...capacity, lines: capacity.lines * columns.count, charsPerLine: Math.max(1, Math.floor(capacity.charsPerLine * share)) }
}

/**
 *  Check explicit font sizes against a readability floor. Enforced for free
 *  `el.add`/`el.set` elements and for placeholder runs that override the
 *  template size. The CALLERS exempt footer/slide-number/date placeholders
 *  and the tool's own prompt boxes (their footer-scale text is intentional)
 *  by not invoking this check for them.
 *
 *  @param target - the element name or placeholder idx the finding refers to
 *  @param sizes - all explicit sizes in pt the element/run carries (may be empty)
 *  @param minPt - the floor in pt; `0` or less disables the check
 *  @param slide - slide address for the report
 *  @returns a warning for the smallest below-floor size, otherwise null
 */
export const lintFontSize = (
    target: { element: string } | { placeholder: number },
    sizes: number[],
    minPt: number,
    slide: SlideAddr
): LintWarning | null => {
    if (minPt <= 0 || sizes.length === 0)
        return null
    const smallest = Math.min(...sizes)
    if (smallest >= minPt)
        return null
    const label = "element" in target
        ? `element '${target.element}'`
        : `placeholder ${target.placeholder}`
    return {
        code: "W_FONT_TOO_SMALL",
        slide,
        ...target,
        fontPt: smallest,
        minPt,
        message: `${label} sets ${smallest}pt -- below the ${minPt}pt `
            + "minimum for readable slides; enlarge it or lower --min-font-pt"
    }
}
