/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/group: plan transformers of `el.group` and `el.ungroup`. A
**  group takes elements of one level (the slide's top level, or one
**  group's children) -- existing ones and ones planned earlier in the
**  document -- under a new name; an ungroup puts a group's children in
**  its place. Neither moves an element on the slide, ids stay (glue and
**  animations with them). The regrouped elements change their addresses
**  at once: later ops of the document address the new group by its name,
**  its members by their path in it, an ungrouped group's children at its
**  level (`plannedTree`), as `state` lists them after the apply.
*/

import { PptcError } from "../../infra/errors.js"
import type { ElGroupOp, ElUngroupOp } from "../../schema/ops.js"
import type { AnimTarget, ElementAddress } from "../../schema/payloads.js"
import type { ShapeInfo } from "../model.js"
import { addressPath, addressText, allElements, descendantsOf, editableShapes, nameMatches, plannedOf, resolveElement, siblings,
    topPlanned, type Found } from "./address.js"
import { resolveEntry } from "./fill-common.js"
import { elementKey, fileStep, type OpHandler, type PlanContext, type PlannedElement, type SlidePlanEntry } from "./registry.js"

/**  the existing element types a group takes (PowerPoint groups no
     placeholder, table or other graphic frame)  */
const GROUPABLE: ShapeInfo["type"][] = [ "textbox", "shape", "picture", "connector", "group", "chart" ]

/**  the planned element types a group takes  */
const GROUPABLE_SPECS = [ "textbox", "shape", "image", "connector", "chart" ]

/**  the label of an element an address found  */
const labelOf = (hit: ReturnType<typeof resolveElement>): string =>
    hit.kind === "planned" ? hit.element.name ?? hit.element.spec.type : hit.found.label

/**  the address path of an existing element as `state` lists it  */
const readPath = (found: Found): string[] => found.shape.path ?? [ found.shape.name ]

/**  whether an animation target (as read) names an element path  */
const targets = (target: AnimTarget, path: string[]): boolean => {
    const el = typeof target === "string" || Array.isArray(target) ? target : target.el
    return JSON.stringify(addressPath(el)) === JSON.stringify(path)
}

/**
 *  Whether a group has animation effects or starts an interactive
 *  sequence after the document's ops so far: the slide's effects as read
 *  (unless an anim.clear or anim.set replace removed them) and the ones
 *  the document plans.
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @param found - the group
 *  @returns true when the group is animated
 */
const animated = (ctx: PlanContext, entry: SlidePlanEntry, found: Found): boolean => {
    const key = found.key
    const anims = entry.anims
    if (anims.some((a) => a.action === "add" && ((a.seq.kind === "trigger" && a.seq.el === key) || a.steps.some((s) => s.target === key))))
        return true
    if (entry.source.kind !== "self")
        return false
    const part = entry.source.part
    const read = ctx.deck.slides.find((s) => s.part === part)?.animations
    if (read === undefined)
        return false
    const path = readPath(found)
    const cleared = (trigger: string | null, target: string | null): boolean => anims.some((a) => a.action === "clear"
        && (a.seq === null || (trigger === null ? a.seq.kind === "main" : a.seq.kind === "trigger" && a.seq.el === trigger))
        && (a.target === null || a.target === target))
    const main = read.main.some((s) => targets(s.target, path) && !cleared(null, key))
    const triggered = read.triggers.some((t) => {
        const trigger = elementKey(addressPath(t.click))
        return (JSON.stringify(addressPath(t.click)) === JSON.stringify(path) && !cleared(trigger, null))
            || t.steps.some((s) => targets(s.target, path) && !cleared(trigger, key))
    })
    return main || triggered
}

/**  op handler: el.group  */
export const elGroup: OpHandler<ElGroupOp> = {
    name: "el.group",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const shapes = editableShapes(ctx, entry)
        const hits = op.els.map((address) => resolveElement(entry, shapes, address))
        const members: (string | PlannedElement)[] = []
        let level: string | null | undefined
        for (const [ i, hit ] of hits.entries()) {
            const label = labelOf(hit)
            if (hit.kind === "planned") {
                if (!GROUPABLE_SPECS.includes(hit.element.spec.type))
                    throw new PptcError("E_SCHEMA", `element '${label}' is a ${hit.element.spec.type} -- PowerPoint groups `
                        + `${GROUPABLE_SPECS.join(", ")} elements only`)
            }
            else if (hit.found.shape.placeholderIdx !== null || !GROUPABLE.includes(hit.found.shape.type))
                throw new PptcError("E_SCHEMA", `element '${label}' is a ${hit.found.shape.type === "placeholder" || hit.found.shape.placeholderIdx !== null
                    ? "placeholder" : hit.found.shape.type} -- PowerPoint groups ${GROUPABLE.join(", ")} elements only (no placeholder, `
                    + "table, SmartArt or media)")
            const parent = (hit.kind === "planned" ? hit.parent : hit.found.parent)?.key ?? null
            if (level !== undefined && parent !== level)
                throw new PptcError("E_SCHEMA", `'${addressText(op.els[i] as ElementAddress)}' lies on another level than `
                    + `'${addressText(op.els[0] as ElementAddress)}' -- a group takes elements of one level (the slide's, or one group's children)`)
            level = parent
            const member = hit.kind === "planned" ? hit.element : hit.found.key
            if (members.includes(member))
                throw new PptcError("E_SCHEMA", `'${label}' is named twice -- give each element once`)
            members.push(member)
        }

        /*  the name: no other element beside the group is addressed by it  */
        const parentFound = level === null || level === undefined ? null
            : allElements(entry, shapes).find((f) => f.key === level) ?? null
        const others = [
            ...siblings(entry, shapes, parentFound).filter((f) => !members.includes(plannedOf(f) ?? f.key)).map((f) => f.name),
            ...parentFound !== null ? [] : topPlanned(entry, shapes).filter((e) => e.name !== null && !members.includes(e))
                .map((e) => e.name as string)
        ]
        const taken = others.filter((other) => nameMatches(other, op.name) || nameMatches(op.name, other))
        if (taken.length > 0)
            throw new PptcError("E_ADDR_AMBIGUOUS", `cannot name the group '${op.name}': ${parentFound === null ? "the slide"
                : `group '${parentFound.label}'`} has ${taken.length === 1 ? "an element" : "elements"} named `
                + `${taken.map((t) => `'${t}'`).join(", ")} -- choose another name`, { conflicts: taken })

        const key = `\u0002group:${ctx.opIndex}`
        const ids = hits.flatMap((h) => h.kind === "existing" && h.found.shape.id > 0 ? [ h.found.shape.id ] : [])
        /*  a member of a group formed earlier in the document lies in the
            new group now: the guard checks it there  */
        for (const step of entry.steps)
            if (step.kind === "group")
                step.group.ids = step.group.ids.filter((id) => !ids.includes(id))
        fileStep(entry, { kind: "group", group: { name: op.name, key, members, ids } })
    }
}

/**  op handler: el.ungroup  */
export const elUngroup: OpHandler<ElUngroupOp> = {
    name: "el.ungroup",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const shapes = editableShapes(ctx, entry)
        const hit = resolveElement(entry, shapes, op.el)
        if (hit.kind === "planned" || hit.found.shape.type !== "group")
            throw new PptcError("E_SCHEMA", `element '${labelOf(hit)}' is a ${hit.kind === "planned" ? hit.element.spec.type
                : hit.found.shape.type}, not a group -- el.ungroup takes a group`)
        const found = hit.found
        if (animated(ctx, entry, found))
            throw new PptcError("E_SCHEMA", `group '${found.label}' is animated (an effect, or an interactive sequence it starts) -- `
                + "ungrouping would remove that; clear its animations first (anim.clear with target or on: {click}), then ungroup "
                + "and animate its elements")
        const inside = descendantsOf(entry, shapes, found).filter((f) => plannedOf(f) === null)
        const turned = (found.shape.rotation ?? 0) !== (found.groups.at(-1)?.rotation ?? 0) || found.shape.flipH === true
            || found.shape.flipV === true
        const frame = inside.find((f) => f.shape.type === "table" || f.shape.type === "chart" || f.shape.type === "other")
        if (turned && frame !== undefined)
            throw new PptcError("E_SCHEMA", `group '${found.label}' is rotated or mirrored and holds a ${frame.shape.type} `
                + `('${frame.label}'), which PowerPoint cannot turn -- ungroup it in PowerPoint`)
        const children = siblings(entry, shapes, found).filter((f) => plannedOf(f) === null)
        /*  a group formed earlier in the document that holds the
            ungrouped one: its children lie in it now; a group ungrouped
            earlier that held it: its children stay, it goes  */
        const id = found.shape.id
        for (const step of entry.steps)
            if (step.kind === "group" && id > 0 && step.group.ids.includes(id))
                step.group.ids = [ ...step.group.ids.filter((i) => i !== id), ...children.flatMap((f) => f.shape.id > 0 ? [ f.shape.id ] : []) ]
            else if (step.kind === "ungroup" && id > 0)
                step.ids = step.ids.filter((i) => i !== id)
        fileStep(entry, { kind: "ungroup", target: found.key, name: found.label, children: children.map((f) => f.key),
            connectors: inside.filter((f) => f.shape.type === "connector" && f.shape.id > 0).map((f) => f.shape.id),
            id, ids: inside.filter((f) => f.shape.id > 0).map((f) => f.shape.id) })
    }
}
