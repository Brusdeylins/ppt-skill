/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/connectors: glued connectors in the plan. An el.add connector
**  end `{el, side}` is resolved to the element it glues to (an existing
**  one -- a group's child too -- or one planned before it); an el.set
**  frame of an element files a `route` step for every connector glued to
**  it (or lying in it, when it is a group) -- connectors glued in
**  PowerPoint as well --, so the engine routes them anew between their
**  ends; an el.rm of an element unglues the connectors glued to it (they
**  keep their place), but not a connector the same document adds.
*/

import { PptcError } from "../../infra/errors.js"
import { GLUE_PRESETS, gluable } from "../geometry.js"
import type { ConnectorEnd, ElementSpec } from "../../schema/payloads.js"
import type { ShapeInfo } from "../model.js"
import type { SlideAddr } from "../lint.js"
import { addressPath, allElements, editableShapes, liesIn, resolveElement } from "./address.js"
import { existingShapes } from "./fill-common.js"
import { elementKey, fileStep, keyWithin, type PlanContext, type PlannedElement, type PlannedGlue,
    type SlidePlanEntry } from "./registry.js"

/**  the element types a connector glues to  */
const GLUE_TYPES = "shapes (" + GLUE_PRESETS.join(", ") + "), textboxes, pictures and placeholders"

/**  whether an existing element takes a glued connector end  */
const gluableShape = (shape: ShapeInfo): boolean =>
    [ "placeholder", "textbox", "picture" ].includes(shape.type) || (shape.type === "shape" && gluable(shape.shape ?? null))

/**  whether a planned element takes a glued connector end  */
const gluableSpec = (spec: ElementSpec): boolean =>
    spec.type === "textbox" || spec.type === "image" || (spec.type === "shape" && gluable(spec.shape))

/**
 *  Resolve the glued ends of an el.add connector: each `{el, side}` end
 *  to the element it addresses -- an existing element (a group's child by
 *  its path) or one planned earlier in the document.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param name - the connector's name for messages
 *  @param ends - its `from` and `to`
 *  @returns the glued ends, undefined when both are points
 *  @throws PptcError E_ADDR_NOTFOUND / E_ADDR_AMBIGUOUS for an address,
 *          E_SCHEMA for an element a connector does not glue to
 */
export const planGlue = (ctx: PlanContext, entry: SlidePlanEntry, name: string,
    ends: { from: ConnectorEnd, to: ConnectorEnd }): PlannedElement["glue"] => {
    const glue: NonNullable<PlannedElement["glue"]> = {}
    for (const key of [ "from", "to" ] as const) {
        const end = ends[key]
        if (Array.isArray(end))
            continue
        const found = resolveElement(entry, editableShapes(ctx, entry), end.el)
        const side = end.side ?? "auto"
        if (found.kind === "planned") {
            if (!gluableSpec(found.element.spec))
                throw new PptcError("E_SCHEMA", `connector '${name}': '${found.element.name ?? ""}' is a `
                    + `${found.element.spec.type === "shape" ? found.element.spec.shape : found.element.spec.type} -- `
                    + `a connector glues to ${GLUE_TYPES}; give the ${key} end as a point [x, y]`)
            glue[key] = { target: found.element, side }
        }
        else {
            const shape = found.found.shape
            if (!gluableShape(shape))
                throw new PptcError("E_SCHEMA", `connector '${name}': '${found.found.label}' is a `
                    + `${shape.type === "shape" ? shape.shape ?? "shape" : shape.type} -- a connector glues to ${GLUE_TYPES}; `
                    + `give the ${key} end as a point [x, y]`)
            glue[key] = { target: found.found.key, side }
        }
    }
    return glue.from === undefined && glue.to === undefined ? undefined : glue
}

/**  a connector glued to elements: an existing one (key, name, shape id)
     or one planned in the document, with the elements its ends glue to  */
interface Glued {
    target: string | PlannedElement
    name: string
    id: number | null
    ends: (string | PlannedElement)[]
}

/**  the glued connectors of a slide as the document leaves them: the
     existing ones with their ends that remain, the planned ones  */
const gluedConnectors = (ctx: PlanContext, entry: SlidePlanEntry): Glued[] => {
    const glued: Glued[] = []
    for (const f of allElements(entry, existingShapes(ctx, entry))) {
        const ends = [ f.shape.from, f.shape.to ].flatMap((g) => g === undefined ? [] : [ elementKey(addressPath(g.el)) ])
            .filter((key) => !entry.removed(key))
        if (f.shape.type === "connector" && ends.length > 0)
            glued.push({ target: f.key, name: f.name, id: f.shape.id, ends })
    }
    for (const planned of entry.elements)
        if (planned.glue !== undefined)
            glued.push({ target: planned, name: planned.name ?? "connector", id: null,
                ends: [ planned.glue.from, planned.glue.to ].flatMap((g: PlannedGlue | undefined) => g === undefined ? [] : [ g.target ]) })
    return glued
}

/**
 *  File a `route` step for every connector an el.set frame of an
 *  existing element moves an end of: the connectors glued to it or to an
 *  element in it (a group), and the glued connectors lying in it. A
 *  connector glued to a geometry pptc knows no connection sites of keeps
 *  its place (`W_CONNECTOR_UNROUTED`).
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param moved - the moved element's key
 *  @param slide - the slide address of a warning
 */
export const planReroutes = (ctx: PlanContext, entry: SlidePlanEntry, moved: string, slide: SlideAddr): void => {
    const shapes = existingShapes(ctx, entry)
    const elements = allElements(entry, shapes)
    for (const c of gluedConnectors(ctx, entry)) {
        /*  a connector lying in a moved group follows an end outside it
            (in a group as the document's regroups leave it)  */
        const inside = c.target !== moved && liesIn(entry, shapes, c.target, moved)
        const ends = c.ends.map((end) => liesIn(entry, shapes, end, moved))
        if (inside ? ends.every((end) => end) : !ends.some((end) => end))
            continue
        const unknown = c.ends.flatMap((end) => {
            const shape = typeof end === "string" ? elements.find((f) => f.key === end)?.shape : undefined
            return shape !== undefined && shape.type === "shape" && !gluable(shape.shape ?? null) ? [ shape.shape ?? "shape" ] : []
        })
        if (unknown.length > 0) {
            ctx.plan.warnings.push({ code: "W_CONNECTOR_UNROUTED", slide, element: c.name,
                message: `connector '${c.name}' keeps its place: it is glued to a ${unknown.join(", ")}, whose connection sites pptc `
                    + "does not know -- route it in PowerPoint (move the shape there once), or rebuild it (el.rm + el.add)" })
            continue
        }
        fileStep(entry, { kind: "route", target: c.target, name: c.name, id: c.id })
    }
}

/**
 *  The glued connectors an el.rm unglues: the existing ones glued to a
 *  removed element (or to one in a removed group) keep their place and
 *  lose that end's glue (`W_CONNECTOR_UNGLUED`); a connector the document
 *  adds glued to it fails -- remove the connector or glue it elsewhere.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param removed - the keys of the existing elements removed, and the
 *                   planned elements cancelled
 *  @param slide - the slide address of a warning
 *  @throws PptcError E_SCHEMA when a planned connector is glued to one
 */
export const planUnglue = (ctx: PlanContext, entry: SlidePlanEntry, removed: { keys: string[], planned: PlannedElement[] },
    slide: SlideAddr): void => {
    const gone = (end: string | PlannedElement): boolean => typeof end === "string"
        ? removed.keys.some((key) => keyWithin(end, key)) : removed.planned.includes(end)
    const unglued: string[] = []
    for (const c of gluedConnectors(ctx, entry)) {
        if ((typeof c.target === "string" && removed.keys.some((key) => keyWithin(c.target as string, key)))
            || (typeof c.target !== "string" && removed.planned.includes(c.target)) || !c.ends.some(gone))
            continue
        if (typeof c.target !== "string")
            throw new PptcError("E_SCHEMA", `connector '${c.name}' added in this document is glued to the element removed -- `
                + "remove the connector first, or glue it to another element")
        unglued.push(c.name)
    }
    if (unglued.length > 0)
        ctx.plan.warnings.push({ code: "W_CONNECTOR_UNGLUED", slide, element: unglued.join(", "),
            message: `connector${unglued.length === 1 ? "" : "s"} ${unglued.map((n) => `'${n}'`).join(", ")} glued to the removed `
                + "element keep their place, unglued at that end -- remove or re-route them (el.rm + el.add)" })
}
