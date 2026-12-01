/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/address: element addresses -- a top-level element by its
**  name, a group's child by its path of names from the top-level group
**  down. One resolver for el.set, el.rm and the glued ends of connectors
**  (and the ops to come that target elements): an address's names choose
**  among the slide's top-level elements, then among a group's children,
**  by their names as the document leaves them (after el.set renames),
**  the removed ones left out. A name matches exactly or as the prefix of
**  a generated `<name>-<uuid>`.
*/

import { PptcError } from "../../infra/errors.js"
import type { ElementAddress } from "../../schema/payloads.js"
import { seedPlaceholderName, type ShapeInfo } from "../model.js"
import { entryLayout, existingShapes } from "./fill-common.js"
import { elementKey, keyPath, keyWithin, type PlanContext, type PlannedElement, type SlidePlanEntry } from "./registry.js"

/**
 *  Match a shape name against an addressed element name. The engine appends
 *  a UUID to generated shape names ("LinkBox-1d22c8b0-..."), so an address
 *  matches exactly or as the prefix before such a suffix.
 *
 *  @param shapeName - actual shape name on the slide
 *  @param address - element name given in the op
 *  @returns true when the shape is addressed by the name
 */
export const nameMatches = (shapeName: string, address: string): boolean =>
    shapeName === address || shapeName.startsWith(`${address}-`)

/**
 *  The names of an address, from the top level down.
 *
 *  @param address - a name or a path
 *  @returns the path (one name for a top-level element)
 */
export const addressPath = (address: ElementAddress): string[] => typeof address === "string" ? [ address ] : address

/**
 *  An address as messages show it: the name, a path joined by " / ".
 *
 *  @param address - a name or a path
 *  @returns the readable address
 */
export const addressText = (address: ElementAddress): string => addressPath(address).join(" / ")

/**  an existing element as an address finds it  */
export interface Found {
    /**  its key in the step list (`elementKey`)  */
    key: string
    /**  its name as the document leaves it  */
    name: string
    /**  the element as read  */
    shape: ShapeInfo
    /**  the groups it lies in, outermost first, as read  */
    groups: ShapeInfo[]
    /**  the group it lies in directly, null at the top level  */
    parent: Found | null
    /**  the address of the element as messages show it  */
    label: string
}

/**  an element an address finds: one planned in the document, or an
     existing one  */
export type Resolved = { kind: "planned", element: PlannedElement } | { kind: "existing", found: Found }

/**
 *  The shapes el.set addresses on a slide: those of a kept slide, the
 *  placeholders of a slide added in this document (`PptcPh-<idx>`).
 *
 *  @param ctx - the plan context
 *  @param entry - the plan entry
 *  @returns the top-level shapes
 */
export const editableShapes = (ctx: PlanContext, entry: SlidePlanEntry): ShapeInfo[] =>
    entry.source.kind === "self" ? existingShapes(ctx, entry)
        : (entryLayout(ctx, entry)?.placeholders ?? []).map((ph) => ({
            name: seedPlaceholderName(ph.idx), id: 0, type: "placeholder", placeholderIdx: ph.idx,
            placeholderKind: ph.kind, frame: null, text: null
        }))

/**  the found form of a shape among its siblings  */
const foundOf = (entry: SlidePlanEntry, shape: ShapeInfo, parent: Found | null): Found => {
    const key = parent === null ? shape.name : elementKey([ ...keyPath(parent.key), shape.name ])
    const name = entry.renamed.get(key) ?? shape.name
    return { key, name, shape, groups: parent === null ? [] : [ ...parent.groups, parent.shape ], parent,
        label: parent === null ? name : `${parent.label} / ${name}` }
}

/**
 *  The existing elements beside an element: the slide's top-level ones,
 *  or the children of its group -- the removed ones left out.
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @param parent - the group, null for the top level
 *  @returns the elements
 */
export const siblings = (entry: SlidePlanEntry, shapes: ShapeInfo[], parent: Found | null): Found[] =>
    (parent === null ? shapes : parent.shape.children ?? []).map((sh) => foundOf(entry, sh, parent)).filter((f) => !entry.removed(f.key))

/**
 *  The existing elements the last name of an address chooses among: the
 *  groups of the path's other names, each found exactly once.
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @param address - the address
 *  @returns the elements, and the group they lie in (null: the top level)
 *  @throws PptcError E_ADDR_NOTFOUND / E_ADDR_AMBIGUOUS for a group of
 *          the path
 */
export const candidates = (entry: SlidePlanEntry, shapes: ShapeInfo[], address: ElementAddress): { list: Found[], parent: Found | null } => {
    const path = addressPath(address)
    let parent: Found | null = null
    let list = siblings(entry, shapes, null)
    for (const name of path.slice(0, -1)) {
        const matches = list.filter((f) => nameMatches(f.name, name))
        const where = parent === null ? "slide has" : `group '${parent.label}' has`
        if (matches.length === 0)
            throw new PptcError("E_ADDR_NOTFOUND", `${where} no element named '${name}'`, { available: list.map((f) => f.name) })
        if (matches.length > 1)
            throw new PptcError("E_ADDR_AMBIGUOUS", `'${name}' matches ${matches.length} elements`,
                { candidates: matches.map((f) => f.name) })
        const group = matches[0] as Found
        if (group.shape.type !== "group")
            throw new PptcError("E_ADDR_NOTFOUND", `element '${group.label}' is a ${group.shape.type}, not a group -- `
                + `'${addressText(address)}' addresses a group's child`)
        parent = group
        list = siblings(entry, shapes, group)
    }
    return { list, parent }
}

/**
 *  Fail for an address an el.group or el.ungroup of the document moved
 *  to another level: an element it regrouped (or one in it), the new
 *  group, a child that left its group.
 *
 *  @param entry - the plan entry
 *  @param hit - the element the address found, null when none
 *  @param address - the address
 *  @throws PptcError E_SCHEMA when the address names what a regroup moved
 */
export const checkRegrouped = (entry: SlidePlanEntry, hit: Resolved | null, address: ElementAddress): void => {
    const first = addressPath(address)[0] as string
    const by = entry.regrouped.find((r) => hit === null ? r.names.some((n) => nameMatches(n, first))
        : hit.kind === "planned" ? r.planned.includes(hit.element) : r.keys.some((k) => keyWithin(hit.found.key, k)))
    if (by !== undefined)
        throw new PptcError("E_SCHEMA", `'${addressText(address)}' was regrouped by op ${by.op} (el.group / el.ungroup) of this `
            + "document -- address the regrouped elements in the next apply, by the names and paths 'state' then lists")
}

/**
 *  The one element an address finds: a top-level name finds an element
 *  planned earlier in the document first, then an existing one; a path
 *  finds an existing group's child.
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @param address - the address
 *  @returns the element
 *  @throws PptcError E_ADDR_NOTFOUND when nothing matches,
 *          E_ADDR_AMBIGUOUS when several elements do
 */
export const resolveElement = (entry: SlidePlanEntry, shapes: ShapeInfo[], address: ElementAddress): Resolved => {
    if (entry.regrouped.length === 0)
        return resolveAddress(entry, shapes, address)
    let hit: Resolved
    try {
        hit = resolveAddress(entry, shapes, address)
    }
    catch (err) {
        if (err instanceof PptcError && err.code === "E_ADDR_NOTFOUND")
            checkRegrouped(entry, null, address)
        throw err
    }
    checkRegrouped(entry, hit, address)
    return hit
}

/**  the one element an address finds (`resolveElement`), regroups aside  */
const resolveAddress = (entry: SlidePlanEntry, shapes: ShapeInfo[], address: ElementAddress): Resolved => {
    const path = addressPath(address)
    const last = path[path.length - 1] as string
    if (path.length === 1) {
        const planned = entry.elements.find((e) => e.name !== null && nameMatches(e.name, last))
        if (planned !== undefined)
            return { kind: "planned", element: planned }
    }
    const { list, parent } = candidates(entry, shapes, address)
    const matches = list.filter((f) => nameMatches(f.name, last))
    if (matches.length === 0)
        throw new PptcError("E_ADDR_NOTFOUND", parent === null ? `slide has no element named '${last}'`
            : `group '${parent.label}' has no element named '${last}'`, { available: list.map((f) => f.name) })
    if (matches.length > 1)
        throw new PptcError("E_ADDR_AMBIGUOUS", `'${addressText(address)}' matches ${matches.length} elements`,
            { candidates: matches.map((f) => f.name) })
    return { kind: "existing", found: matches[0] as Found }
}

/**
 *  Every existing element of a slide with the groups it lies in -- the
 *  top-level ones and the groups' children, the removed ones left out.
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @returns the elements, a group before its children
 */
export const allElements = (entry: SlidePlanEntry, shapes: ShapeInfo[]): Found[] => {
    const out: Found[] = []
    const walk = (parent: Found | null): void => {
        for (const f of siblings(entry, shapes, parent)) {
            out.push(f)
            if (f.shape.type === "group")
                walk(f)
        }
    }
    walk(null)
    return out
}

/**
 *  Check a new name of an element (el.set `rename`): no element beside
 *  it -- on the slide, or in its group -- may be addressed by it, nor may
 *  it be addressed by theirs (a name matches as the prefix of a
 *  generated `<name>-<uuid>` too).
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @param target - the element renamed
 *  @param name - its new name
 *  @throws PptcError E_ADDR_AMBIGUOUS when the name would address two
 *          elements
 */
export const checkRename = (entry: SlidePlanEntry, shapes: ShapeInfo[], target: Resolved, name: string): void => {
    const parent = target.kind === "existing" ? target.found.parent : null
    const others = [
        ...siblings(entry, shapes, parent).filter((f) => target.kind !== "existing" || f.key !== target.found.key).map((f) => f.name),
        ...parent !== null ? [] : entry.elements.filter((e) => e.name !== null && (target.kind !== "planned" || e !== target.element))
            .map((e) => e.name as string)
    ]
    const taken = others.filter((other) => nameMatches(other, name) || nameMatches(name, other))
    if (taken.length > 0)
        throw new PptcError("E_ADDR_AMBIGUOUS", `cannot rename to '${name}': ${parent === null ? "the slide" : `group '${parent.label}'`} `
            + `has ${taken.length === 1 ? "an element" : "elements"} named ${taken.map((t) => `'${t}'`).join(", ")} -- choose another name`,
        { conflicts: taken })
}

/**
 *  The existing element of a key, null when it is gone.
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @param key - the key
 *  @returns the element
 */
export const elementOfKey = (entry: SlidePlanEntry, shapes: ShapeInfo[], key: string): Found | null =>
    allElements(entry, shapes).find((f) => f.key === key) ?? null
