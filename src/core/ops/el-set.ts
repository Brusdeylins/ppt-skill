/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/el-set: plan transformer of `el.set` -- the in-place change of
**  one named element: text, frame, fill (with transparency)/border/font
**  color, alt text and title, the click target (URL or slide link), the
**  image of a picture, the cells and rows of a table, the data of a chart,
**  the stacking order (a `zOrder` step). Every field is checked against the
**  element's type. An element planned earlier in the same document has its
**  spec patched; an existing one gets an `edit` step. A table's rows and
**  columns are tracked through the document (`el-set-table.ts`), so cell
**  addresses, merges and row and column counts are checked at plan time; a
**  table style is resolved to its GUID (built in or the deck's); chart
**  data is checked against the chart's (`el-set-chart.ts`).
*/

import { PptcError } from "../../infra/errors.js"
import type { ElSetOp } from "../../schema/ops.js"
import { DESIGN_STYLES, ROUNDED_SHAPES, focusPoint, type DesignStyle, type ElementSpec, type Paragraph,
    type RichText } from "../../schema/payloads.js"
import { designFields, designTarget, isDesignStyle } from "../styles.js"
import type { DeckTableStyle } from "../table-styles.js"
import type { Frame, ShapeInfo } from "../model.js"
import { lintElementOverlap, lintFontSize, lintSlideBounds, richTextSizes, richTextToPlain } from "../lint.js"
import { bandTag, entryLayout, resolveEntry } from "./fill-common.js"
import { PROMPT_BOX_PREFIX, blank, coveringOverlaps, lintPlacement, overlapObstacles, plainPanel, plannedAtBack, plannedExtent, plannedFrame,
    rotatedBox, specFrame, tableStyleId, textless } from "./elements.js"
import { addressPath, checkRename, editableShapes, resolveElement, type Found } from "./address.js"
import { planReroutes } from "./connectors.js"
import { fileStep, slideAddrOf, type ElementPatch, type OpHandler, type PlanContext, type SlidePlanEntry } from "./registry.js"
import { applyTableEdit, patchTable, tableModel } from "./el-set-table.js"
import { chartFacts, checkChartData, patchChart } from "./el-set-chart.js"

/**  an element type as el.set distinguishes it  */
type EditType = ShapeInfo["type"]

/**  every element type  */
const ALL: EditType[] = [ "placeholder", "textbox", "shape", "picture", "table", "chart", "connector", "group", "other" ]

/**  the existing element types each el.set field applies to  */
const EXISTING_TYPES: Record<keyof ElementPatch, EditType[]> = {
    text: [ "placeholder", "textbox", "shape" ],
    frame: ALL,
    fill: [ "placeholder", "textbox", "shape" ],
    transparency: [ "placeholder", "textbox", "shape" ],
    border: [ "placeholder", "textbox", "shape", "picture", "connector" ],
    borderPt: [ "placeholder", "textbox", "shape", "picture", "connector" ],
    dash: [ "placeholder", "textbox", "shape", "picture", "connector" ],
    shadow: [ "placeholder", "textbox", "shape", "picture" ],
    glow: [ "placeholder", "textbox", "shape", "picture" ],
    radius: [ "shape" ],
    fontColor: [ "placeholder", "textbox", "shape" ],
    altText: ALL,
    title: ALL,
    hyperlink: [ "placeholder", "textbox", "shape", "picture" ],
    image: [ "picture" ],
    cells: [ "table" ],
    addRows: [ "table" ],
    removeRows: [ "table" ],
    addCols: [ "table" ],
    removeCols: [ "table" ],
    style: [ "table", "textbox", "shape", "connector" ],
    banding: [ "table" ],
    data: [ "chart" ],
    zOrder: ALL,
    rename: ALL,
    columns: [ "placeholder", "textbox", "shape" ],
    columnGap: [ "placeholder", "textbox", "shape" ],
    focus: [ "picture" ]
}

/**  the planned element types each el.set field applies to  */
const PLANNED_TYPES: Record<keyof ElementPatch, ElementSpec["type"][]> = {
    text: [ "textbox", "shape" ],
    frame: [ "textbox", "shape", "table", "chart", "image" ],
    fill: [ "textbox", "shape" ],
    transparency: [ "textbox", "shape" ],
    border: [ "textbox", "shape", "connector" ],
    borderPt: [ "textbox", "shape", "connector" ],
    dash: [ "textbox", "shape", "connector" ],
    shadow: [ "textbox", "shape", "image" ],
    glow: [ "textbox", "shape", "image" ],
    radius: [ "shape" ],
    fontColor: [ "textbox", "shape" ],
    altText: [ "textbox", "shape", "table", "chart", "image", "connector" ],
    title: [ "textbox", "shape", "table", "chart", "image", "connector" ],
    hyperlink: [ "textbox", "shape", "image" ],
    image: [ "image" ],
    cells: [ "table" ],
    addRows: [ "table" ],
    removeRows: [ "table" ],
    addCols: [ "table" ],
    removeCols: [ "table" ],
    style: [ "table", "textbox", "shape", "connector" ],
    banding: [ "table" ],
    data: [ "chart" ],
    zOrder: [ "textbox", "shape", "table", "chart", "image", "connector" ],
    rename: [ "textbox", "shape", "table", "chart", "image", "connector" ],
    columns: [ "textbox", "shape" ],
    columnGap: [ "textbox", "shape" ],
    focus: [ "image" ]
}

/**  preset geometries of lines and connectors (el.add draws a connector
     as a line autoshape)  */
const LINE_GEOMETRY = /^(line|straightConnector\d|bentConnector\d|curvedConnector\d)$/

/**  the given fields of an el.set  */
const fieldsOf = (patch: ElementPatch): (keyof ElementPatch)[] =>
    (Object.keys(patch) as (keyof ElementPatch)[]).filter((k) => patch[k] !== undefined)

/**  reject a field the element's type does not take  */
const checkFields = <T extends string>(name: string, type: T, fields: (keyof ElementPatch)[],
    allowed: Record<keyof ElementPatch, T[]>): void => {
    for (const field of fields)
        if (!allowed[field].includes(type))
            throw new PptcError("E_SCHEMA", `element '${name}' is a ${type} -- '${field}' applies to `
                + `${allowed[field].join(", ")} only`)
}

/**  rich text with every run in one color  */
const colored = (text: RichText, color: string): RichText =>
    typeof text === "string"
        ? text.split("\n").map((line) => ({ text: line, color }))
        : text.map((p): Paragraph => p.runs === undefined ? { ...p, color } : { ...p, runs: p.runs.map((r) => ({ ...r, color })) })

/**  a design style's name checked: a textbox, shape or connector takes
     one of DESIGN_STYLES  */
const designStyleOf = (name: string, style: string): DesignStyle => {
    if (!isDesignStyle(style))
        throw new PptcError("E_SCHEMA", `element '${name}': '${style}' is no design style -- one of ${DESIGN_STYLES.join(", ")} `
            + "(a table style is for tables)")
    return style
}

/**  patch the spec of an element planned earlier in the same document  */
const patchSpec = (spec: ElementSpec, set: ElementPatch, name: string, styles: DeckTableStyle[]): void => {
    checkFields(name, spec.type, fieldsOf(set), PLANNED_TYPES)
    /*  a design style restyles the element: its fields replace the
        element's, the fields the op gives win (they follow)  */
    const target = designTarget(spec)
    if (set.style !== undefined && spec.type !== "table" && target !== null) {
        const fields = designFields(designStyleOf(name, set.style), target, name)
        const own = spec as Record<string, unknown>
        for (const [ key, value ] of Object.entries(fields))
            if (spec.type === "connector" && (key === "border" || key === "borderPt"))
                own[key === "border" ? "color" : "widthPt"] = value
            else if (spec.type !== "connector" && (key !== "radius" || spec.type === "shape"))
                own[key] = value
        if (typeof own.fill === "object" && fields.fill !== undefined)
            delete own.transparency
    }
    if (set.frame?.w === 0 || set.frame?.h === 0)
        throw new PptcError("E_SCHEMA", `element '${name}' is a ${spec.type} -- a zero 'w' or 'h' `
            + "applies to existing lines and connectors only")
    if (spec.type !== "connector" && set.frame !== undefined)
        for (const [ key, value ] of Object.entries(set.frame))
            if (value !== undefined)
                (spec.frame as Record<string, number>)[key] = value
    if (set.altText !== undefined)
        spec.altText = set.altText
    if (set.title !== undefined)
        spec.title = set.title
    if (set.hyperlink !== undefined && (spec.type === "textbox" || spec.type === "shape" || spec.type === "image")) {
        if (set.hyperlink === "")
            delete spec.hyperlink
        else
            spec.hyperlink = set.hyperlink
    }
    switch (spec.type) {
        case "textbox":
        case "shape":
            if (set.text !== undefined)
                spec.text = set.text
            if (set.fill !== undefined) {
                spec.fill = set.fill
                if (typeof set.fill !== "string")
                    delete spec.transparency
            }
            if (set.transparency !== undefined) {
                if (typeof spec.fill !== "string")
                    throw new PptcError("E_SCHEMA", `element '${name}' has no solid fill -- give 'fill' with 'transparency' `
                        + "(a gradient's stops take their own)")
                spec.transparency = set.transparency
            }
            if (set.shadow !== undefined)
                spec.shadow = set.shadow
            if (set.glow !== undefined)
                spec.glow = set.glow
            if (set.radius !== undefined && spec.type === "shape") {
                if (!(ROUNDED_SHAPES as readonly string[]).includes(spec.shape))
                    throw new PptcError("E_SCHEMA", `element '${name}' is a ${spec.shape} -- 'radius' needs a rounded shape `
                        + `(${ROUNDED_SHAPES.join(", ")})`)
                spec.radius = set.radius
            }
            if (set.border !== undefined)
                spec.border = set.border
            if (set.borderPt !== undefined)
                spec.borderPt = set.borderPt
            if (set.dash !== undefined) {
                if (spec.border === undefined && !(spec.type === "shape" && spec.shape === "line"))
                    throw new PptcError("E_SCHEMA", `element '${name}' has no border -- give 'border' with 'dash'`)
                spec.dash = set.dash
            }
            if (set.columns !== undefined)
                spec.columns = set.columns
            if (set.columnGap !== undefined)
                spec.columnGap = set.columnGap
            if (set.fontColor !== undefined && spec.type === "shape")
                spec.fontColor = set.fontColor
            else if (set.fontColor !== undefined && spec.type === "textbox")
                spec.text = colored(spec.text, set.fontColor)
            break
        case "connector":
            if (set.border !== undefined)
                spec.color = set.border
            if (set.borderPt !== undefined)
                spec.widthPt = set.borderPt
            if (set.dash !== undefined)
                spec.dash = set.dash
            break
        case "image":
            if (set.shadow !== undefined)
                spec.shadow = set.shadow
            if (set.glow !== undefined)
                spec.glow = set.glow
            if (set.image !== undefined)
                spec.path = set.image
            /*  a focus: the image covers the frame, cut at it  */
            if (set.focus !== undefined) {
                spec.fit = "crop"
                spec.focus = set.focus
            }
            break
        case "table":
            if ([ set.cells, set.addRows, set.removeRows, set.addCols, set.removeCols, set.style, set.banding ].some((f) => f !== undefined))
                patchTable(spec, set, name, styles)
            /*  the width the op gives holds: the columns, those it added
                too, are scaled to it  */
            if (set.frame?.w !== undefined)
                spec.frame.w = set.frame.w
            break
        case "chart":
            if (set.data !== undefined)
                patchChart(spec, set.data, name)
            break
        default:
            break
    }
}

/**  the frame patch of an existing element, complete (x, y, w, h) when
     the element inherits its frame -- from its layout placeholder, which
     the engine then writes into the slide. An element with a transform
     of its own (even a zero-height line) or one an earlier el.set gave
     takes the patch as it is.  */
const completeFrame = (ctx: PlanContext, entry: SlidePlanEntry, shape: ShapeInfo, label: string,
    patch: NonNullable<ElementPatch["frame"]>): NonNullable<ElementPatch["frame"]> => {
    if (shape.frame !== null || entry.edits.some((e) => e.name === shape.name && e.set.frame !== undefined))
        return patch
    const inherited = shape.placeholderIdx === null ? null
        : entryLayout(ctx, entry)?.placeholders.find((p) => p.idx === shape.placeholderIdx)?.frame ?? null
    const base: Partial<Frame> = inherited ?? {}
    const full = { x: patch.x ?? base.x, y: patch.y ?? base.y, w: patch.w ?? base.w, h: patch.h ?? base.h }
    if (full.x === undefined || full.y === undefined || full.w === undefined || full.h === undefined)
        throw new PptcError("E_SCHEMA", `element '${label}' inherits its frame and the layout gives none -- `
            + "set x, y, w and h")
    return { ...patch, x: full.x, y: full.y, w: full.w, h: full.h }
}

/**  the top-level element an element lies in (or is)  */
const outermost = (found: Found): Found => found.parent === null ? found : outermost(found.parent)

/**  op handler: el.set  */
export const elSet: OpHandler<ElSetOp> = {
    name: "el.set",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const set = Object.fromEntries(Object.entries(op)
            .filter(([ key ]) => ![ "op", "slide", "name" ].includes(key))) as ElementPatch
        const slideAddr = slideAddrOf(ctx, entry)
        const path = addressPath(op.name)
        const prompt = path.length === 1 && (path[0] as string).startsWith(PROMPT_BOX_PREFIX)
        const shapes = editableShapes(ctx, entry)

        /*  the new text is rendered verbatim, so it gets the same
            readability lint as el.add (prompt boxes stay exempt)  */
        if (!prompt && op.text !== undefined) {
            const tooSmall = lintFontSize({ element: path.join(" / ") }, richTextSizes(op.text), ctx.minFontPt, slideAddr)
            if (tooSmall !== null)
                ctx.plan.warnings.push(tooSmall)
        }

        /*  an element generated earlier in the same run: patch its spec  */
        const resolved = resolveElement(entry, shapes, op.name)
        if (set.rename !== undefined)
            checkRename(entry, shapes, resolved, set.rename)
        if (resolved.kind === "planned") {
            const planned = resolved.element
            const label = planned.name ?? planned.spec.type
            const panel = plainPanel(planned.spec)
            /*  a planned element in a group the document forms is
                generated where its spec says, then grouped: a frame given
                after the group moved or turned would not follow it  */
            for (let group = resolved.parent; set.frame !== undefined && group !== null; group = group.parent)
                if (entry.edits.some((e) => e.name === group?.key && e.set.frame !== undefined))
                    throw new PptcError("E_SCHEMA", `element '${label}' lies in group '${group.label}', whose frame an earlier op `
                        + "of this document set -- set the element's frame before that op, or move the group itself")
            patchSpec(planned.spec, set, label, ctx.deck.tableStyles ?? [])
            if (set.zOrder !== undefined)
                fileStep(entry, { kind: "zOrder", target: planned, zOrder: set.zOrder })
            if (set.rename !== undefined) {
                planned.name = set.rename
                planned.rename = set.rename
                planned.spec.name = set.rename
            }
            const frame = specFrame(planned.spec)
            if (set.frame !== undefined && !prompt && frame !== null && set.zOrder !== "back") {
                /*  in a group the document forms: the group is no obstacle, the texts
                    of its other elements are  */
                const self = resolved.parent === null ? planned.name : outermost(resolved.parent).key
                const inner = resolved.parent === null ? null : planned
                const overlap = lintElementOverlap(label, frame, overlapObstacles(ctx, entry, self, inner), slideAddr)
                if (overlap !== null)
                    ctx.plan.warnings.push(overlap)
            }
            /*  the moved element's edges against the template's guides
                (a planned connector takes no frame)  */
            if (set.frame !== undefined && !prompt && planned.spec.type !== "connector"
                && !(planned.spec.type === "shape" && planned.spec.shape === "line") && !plannedAtBack(entry, planned))
                lintPlacement(ctx, label, planned.spec.frame, slideAddr)
            /*  a panel that gets text: what lies over it hides that text  */
            if (panel && !prompt && frame !== null && !blank((planned.spec as { text?: RichText }).text)
                && !plannedAtBack(entry, planned))
                ctx.plan.warnings.push(...coveringOverlaps(ctx, entry, planned, label, frame, slideAddr))
            return
        }

        /*  otherwise the element exists on the slide: the planner's model
            names it by its key (a group's child by its path)  */
        const found = resolved.found
        const key = found.key
        const label = found.label
        const target: ShapeInfo = { ...found.shape, name: key }
        /*  a slide number or date an earlier op turned off is gone  */
        if ((target.placeholderKind === "slideNumber" && entry.slideNumber === false)
            || (target.placeholderKind === "date" && entry.date === false))
            throw new PptcError("E_ADDR_NOTFOUND", `element '${label}' was removed by an earlier op `
                + `(slide.fill ${target.placeholderKind}: false)`)

        /*  a picture placeholder filled in this document is a picture  */
        const imageFill = entry.fills.find((f) => f.image !== undefined && f.phName === key)
        const type: EditType = imageFill !== undefined ? "picture"
            : target.type === "shape" && LINE_GEOMETRY.test(target.shape ?? "") ? "connector" : target.type
        if ((set.image !== undefined || set.focus !== undefined) && type === "placeholder" && target.placeholderKind === "picture")
            throw new PptcError("E_SCHEMA",
                `element '${label}' is an empty picture placeholder -- fill it with slide.fill 'image'`)
        checkFields(label, type, fieldsOf(set), EXISTING_TYPES)
        if (set.radius !== undefined && !(ROUNDED_SHAPES as readonly string[]).includes(target.shape ?? ""))
            throw new PptcError("E_SCHEMA", `element '${label}' is a ${target.shape ?? "shape"} -- 'radius' needs a rounded shape `
                + `(${ROUNDED_SHAPES.join(", ")})`)
        if (typeof set.fill === "object" && set.transparency !== undefined)
            throw new PptcError("E_SCHEMA", `element '${label}': 'transparency' needs a solid 'fill' (a gradient's stops take their own)`)
        /*  a design style becomes the fields it stands for, the fields the
            op gives win  */
        if (set.style !== undefined && type !== "table") {
            const shape = type === "connector" ? "line" : target.shape ?? "rect"
            const fields = designFields(designStyleOf(label, set.style), type === "connector" ? "line"
                : (ROUNDED_SHAPES as readonly string[]).includes(shape) ? "rounded" : "box", label)
            for (const [ key, value ] of Object.entries(fields))
                (set as Record<string, unknown>)[key] ??= value
            delete set.style
        }
        if (set.frame?.rotation !== undefined && [ "table", "chart", "other" ].includes(type))
            throw new PptcError("E_SCHEMA", `element '${label}' is a ${type} -- it cannot be rotated`)
        /*  only a line or connector may be flat (a horizontal or vertical one)  */
        if ((set.frame?.w === 0 || set.frame?.h === 0) && type !== "connector")
            throw new PptcError("E_SCHEMA", `element '${label}' is a ${type} -- a zero 'w' or 'h' `
                + "applies to lines and connectors only")
        /*  a glued connector follows its ends; a group's child takes a
            frame in slide coordinates, which a turned or mirrored group
            does not map back plainly  */
        if (set.frame !== undefined && (target.from !== undefined || target.to !== undefined))
            throw new PptcError("E_SCHEMA", `connector '${label}' is glued to elements -- it follows them: move them `
                + "(el.set frame), or rebuild the connector (el.rm + el.add)")
        if (set.frame !== undefined && found.groups.some((g) => (g.rotation ?? 0) !== 0 || g.flipH === true || g.flipV === true))
            throw new PptcError("E_SCHEMA", `element '${label}' lies in a rotated or mirrored group -- its frame cannot be set; `
                + "move the group itself")

        /*  the image of a placeholder filled in this document is the fill's  */
        if (imageFill !== undefined && set.image !== undefined) {
            imageFill.image = set.image
            delete set.image
        }
        if (imageFill !== undefined && set.focus !== undefined) {
            imageFill.fit = "crop"
            imageFill.focus = focusPoint(set.focus)
            delete set.focus
        }
        /*  rows or columns added or removed resize the table: its new
            frame is linted below, once  */
        const resized = type === "table"
            && [ set.addRows, set.removeRows, set.addCols, set.removeCols ].some((f) => f !== undefined)
        /*  a group's child lies in its group (one the document forms
            too): the top-level group is no obstacle, the texts of its
            other elements are  */
        const self = outermost(found).key
        const inner = found.parent === null ? null : key
        if (set.frame !== undefined) {
            set.frame = completeFrame(ctx, entry, target, label, set.frame)
            const before = plannedFrame(entry, key, target.frame)
            const given = Object.fromEntries(Object.entries(set.frame).filter(([ , v ]) => v !== undefined))
            const f = { ...before, ...given }
            /*  a line keeps a length: flat in one direction at most  */
            const extent = type === "connector" ? { ...plannedExtent(entry, key, target.frame), ...given } : null
            if (extent !== null && extent.w === 0 && extent.h === 0)
                throw new PptcError("E_SCHEMA", `element '${label}' is a line -- its frame would have no length `
                    + "('w' and 'h' both 0); give it a width or a height")
            const frame = rotatedBox(f as Frame & { rotation?: number })
            if (!prompt && frame !== null && set.zOrder !== "back" && !resized) {
                const overlap = lintElementOverlap(label, frame, overlapObstacles(ctx, entry, self, inner), slideAddr)
                if (overlap !== null)
                    ctx.plan.warnings.push(overlap)
            }
            /*  the moved element's edges against the template's guides --
                not a line or connector, nor one at the back  */
            if (!prompt && type !== "connector" && typeof f.x === "number" && typeof f.y === "number"
                && set.zOrder !== "back" && !plannedAtBack(entry, key) && !resized)
                lintPlacement(ctx, label, f as Frame & { rotation?: number }, slideAddr)
        }
        /*  a transparency applies to a solid fill: the new one, one an
            earlier el.set gave, or the element's own  */
        const lastFill = entry.edits.findLast((e) => e.name === key && e.set.fill !== undefined)?.set.fill ?? target.fill
        if (set.transparency !== undefined && set.fill === undefined && typeof lastFill !== "string")
            throw new PptcError("E_SCHEMA", `element '${label}' has no solid fill of its own -- `
                + "give 'fill' with 'transparency'")
        if (type === "table") {
            const model = tableModel(target, entry.edits)
            applyTableEdit(model, set, label)
            const at = plannedFrame(entry, key, target.frame)
            if (resized && at !== null) {
                /*  the frame follows the rows and columns: the placement
                    lints of a moved element, and the slide's bounds  */
                const sum = (sizes: number[]): number => sizes.reduce((a, b) => a + b, 0)
                const frame = { x: set.frame?.x ?? at.x, y: set.frame?.y ?? at.y, w: sum(model.widths), h: sum(model.heights) }
                const back = set.zOrder === "back" || (set.zOrder === undefined && plannedAtBack(entry, key))
                if (!back) {
                    const overlap = lintElementOverlap(label, frame, overlapObstacles(ctx, entry, self, inner), slideAddr)
                    if (overlap !== null)
                        ctx.plan.warnings.push(overlap)
                    lintPlacement(ctx, label, frame, slideAddr)
                }
                const outside = lintSlideBounds(label, frame, ctx.deck.slideSize, slideAddr)
                if (outside !== null)
                    ctx.plan.warnings.push(outside)
            }
        }
        if (set.style !== undefined)
            set.style = tableStyleId(set.style, label, ctx.deck.tableStyles ?? [])
        if (set.data !== undefined) {
            const facts = chartFacts(target, entry.edits)
            if (facts === null)
                throw new PptcError("E_SCHEMA", `chart '${label}' has no data pptc can read (a missing or `
                    + "malformed chart part) -- rebuild it (el.rm + el.add)")
            checkChartData(label, facts, set.data)
        }
        if (set.text !== undefined && found.groups.length === 0 && (target.placeholderKind === "title" || target.placeholderIdx === 0))
            entry.title = richTextToPlain(set.text).join(" ")
        /*  a footer-band placeholder set anew in the document: what that
            step left  */
        const band = bandTag(entry, target)
        if (set.zOrder !== undefined) {
            fileStep(entry, { kind: "zOrder", target: key, zOrder: set.zOrder, ...band !== undefined && { band } })
            delete set.zOrder
        }
        if (set.rename !== undefined)
            entry.renamed.set(key, set.rename)
        const panel = textless(entry, target)
        if (fieldsOf(set).length > 0)
            fileStep(entry, { kind: "edit", edit: { name: key, set, ...band !== undefined && { band },
                ...entry.source.kind === "self" && { id: target.id } } })
        /*  the connectors glued to the moved element follow it  */
        if (set.frame !== undefined)
            planReroutes(ctx, entry, key, slideAddr)
        /*  a panel that gets text: what lies over it hides that text  */
        if (panel && !prompt && !textless(entry, target) && !plannedAtBack(entry, key)) {
            const frame = plannedFrame(entry, key, target.frame)
            if (frame !== null)
                ctx.plan.warnings.push(...coveringOverlaps(ctx, entry, key, label, frame, slideAddr))
        }
    }
}
