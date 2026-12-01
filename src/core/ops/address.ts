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
**  a generated `<name>-<uuid>`. The elements lie as the document leaves
**  them: an el.group or el.ungroup of the document regroups the tree
**  (`plannedTree`) -- a group's members are its children, an ungrouped
**  group's children lie in its place --, every element keeping its key.
*/

import { PptcError } from "../../infra/errors.js"
import type { ElementAddress } from "../../schema/payloads.js"
import { coverBox } from "../geometry.js"
import { seedPlaceholderName, type Frame, type ShapeInfo } from "../model.js"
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

/**  an element an address finds: one planned in the document (with the
     group it lies in, null at the top level), or an existing one  */
export type Resolved = { kind: "planned", element: PlannedElement, parent: Found | null } | { kind: "existing", found: Found }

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

/**  the key of an element of the planned tree (`plannedTree`): it keeps
     the one it had before a regroup moved it, a new group has its step's  */
const TREE_KEYS = new WeakMap<ShapeInfo, string>()

/**  the planned element a node of the planned tree stands for (a member
     of a group the document forms)  */
const TREE_PLANNED = new WeakMap<ShapeInfo, PlannedElement>()

/**  the element types of the planned element types  */
const SPEC_TYPES: Record<string, ShapeInfo["type"]> = {
    textbox: "textbox", shape: "shape", image: "picture", connector: "connector", chart: "chart", table: "table"
}

/**  a planned element as a node of the planned tree: its name, type and
     frame (unrotated, its rotation beside it, as `state` reads them)  */
const plannedNode = (element: PlannedElement): ShapeInfo => {
    const spec = element.spec
    const f = spec.type === "connector" ? null : spec.frame
    const node: ShapeInfo = { name: element.rename ?? element.name ?? spec.type, id: 0, type: SPEC_TYPES[spec.type] ?? "other",
        placeholderIdx: null, placeholderKind: null, text: null,
        frame: f === null || f.w === undefined || f.h === undefined ? null : { x: f.x, y: f.y, w: f.w, h: f.h },
        ...f !== null && f.rotation !== undefined && f.rotation !== 0 && { rotation: f.rotation } }
    TREE_PLANNED.set(node, element)
    return node
}

/**  the box a new group takes: the bounds of its members' turned boxes
     (as the engine's `groupShapes` computes it), null without frames  */
const groupFrame = (members: ShapeInfo[]): Frame | null => {
    const covers = members.flatMap((m) => m.frame === null ? [] : [ coverBox({ ...m.frame, rot: m.rotation ?? 0,
        flipH: m.flipH === true, flipV: m.flipV === true }) ])
    if (covers.length === 0)
        return null
    const x = Math.min(...covers.map((c) => c.x))
    const y = Math.min(...covers.map((c) => c.y))
    return { x, y, w: Math.max(...covers.map((c) => c.x + c.w)) - x, h: Math.max(...covers.map((c) => c.y + c.h)) - y }
}

/**
 *  The slide's elements as the regroups of the document leave them (the
 *  slide's `group` and `ungroup` steps replayed in order): a group's
 *  members -- existing elements and elements planned earlier -- become
 *  the children of a new group where the frontmost one lay, an
 *  ungrouped group's children take its place. Nothing moves: every
 *  element keeps its frame and its key. Without regroups the shapes as
 *  given.
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @returns the top-level elements, and the planned elements that lie in
 *           a group the document forms
 */
export const plannedTree = (entry: SlidePlanEntry, shapes: ShapeInfo[]): { top: ShapeInfo[], grouped: Set<PlannedElement> } => {
    const grouped = new Set<PlannedElement>()
    if (!entry.steps.some((s) => s.kind === "group" || s.kind === "ungroup"))
        return { top: shapes, grouped }
    const clone = (shape: ShapeInfo, parent: string | null): ShapeInfo => {
        const key = parent === null ? shape.name : elementKey([ ...keyPath(parent), shape.name ])
        const node: ShapeInfo = { ...shape, ...shape.children !== undefined && { children: shape.children.map((c) => clone(c, key)) } }
        TREE_KEYS.set(node, key)
        return node
    }
    const top = shapes.map((sh) => clone(sh, null))

    /*  the list an element lies in and its place there  */
    const locate = (pick: (node: ShapeInfo) => boolean): { list: ShapeInfo[], at: number } | null => {
        const walk = (list: ShapeInfo[]): { list: ShapeInfo[], at: number } | null => {
            for (const [ at, node ] of list.entries()) {
                if (pick(node))
                    return { list, at }
                const inner = node.children === undefined ? null : walk(node.children)
                if (inner !== null)
                    return inner
            }
            return null
        }
        return walk(top)
    }
    for (const step of entry.steps)
        if (step.kind === "group") {
            const placed = step.group.members.map((m) => typeof m === "string"
                ? locate((node) => TREE_KEYS.get(node) === m) : locate((node) => TREE_PLANNED.get(node) === m))
            const list = placed.find((p) => p !== null)?.list ?? top
            const front = Math.max(-1, ...placed.flatMap((p) => p === null ? [] : [ p.at ]))
            const nodes = step.group.members.map((m, i) => {
                const p = placed[i]
                if (p !== null && p !== undefined)
                    return p.list[p.at] as ShapeInfo
                return typeof m === "string" ? null : plannedNode(m)
            }).filter((n): n is ShapeInfo => n !== null)
            /*  in their stacking order: the elements of the level first,
                the planned ones added in front of them after  */
            const order = (n: ShapeInfo): number => {
                const at = list.indexOf(n)
                return at >= 0 ? at : list.length + entry.elements.indexOf(TREE_PLANNED.get(n) as PlannedElement)
            }
            nodes.sort((a, b) => order(a) - order(b))
            const node: ShapeInfo = { name: step.group.name, id: 0, type: "group", placeholderIdx: null, placeholderKind: null,
                frame: groupFrame(nodes), text: null, children: nodes }
            TREE_KEYS.set(node, step.group.key)
            const before = nodes.filter((n) => list.indexOf(n) >= 0 && list.indexOf(n) < front).length
            for (const n of nodes) {
                const at = list.indexOf(n)
                if (at >= 0)
                    list.splice(at, 1)
            }
            list.splice(front < 0 ? list.length : front - before, 0, node)
        }
        else if (step.kind === "ungroup") {
            const p = locate((node) => TREE_KEYS.get(node) === step.target)
            const node = p === null ? undefined : p.list[p.at]
            if (p !== null && node !== undefined)
                p.list.splice(p.at, 1, ...node.children ?? [])
        }
    const collect = (list: ShapeInfo[]): void => {
        for (const node of list) {
            const planned = TREE_PLANNED.get(node)
            if (planned !== undefined)
                grouped.add(planned)
            collect(node.children ?? [])
        }
    }
    collect(top.flatMap((node) => node.children ?? []))
    return { top: top.filter((node) => !TREE_PLANNED.has(node)), grouped }
}

/**
 *  The planned element a found element stands for (a member of a group
 *  the document forms), null for an existing one.
 *
 *  @param found - the element
 *  @returns the planned element
 */
export const plannedOf = (found: Found): PlannedElement | null => TREE_PLANNED.get(found.shape) ?? null

/**  the found form of a shape among its siblings  */
const foundOf = (entry: SlidePlanEntry, shape: ShapeInfo, parent: Found | null): Found => {
    const key = TREE_KEYS.get(shape) ?? (parent === null ? shape.name : elementKey([ ...keyPath(parent.key), shape.name ]))
    const planned = TREE_PLANNED.get(shape)
    const name = planned !== undefined ? planned.rename ?? planned.name ?? planned.spec.type : entry.renamed.get(key) ?? shape.name
    return { key, name, shape, groups: parent === null ? [] : [ ...parent.groups, parent.shape ], parent,
        label: parent === null ? name : `${parent.label} / ${name}` }
}

/**
 *  The existing elements beside an element: the slide's top-level ones,
 *  or the children of its group -- the removed ones left out -- as the
 *  regroups of the document leave them (a group's children include the
 *  planned elements it took).
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @param parent - the group, null for the top level
 *  @param removed - whether the removed ones count too
 *  @returns the elements
 */
export const siblings = (entry: SlidePlanEntry, shapes: ShapeInfo[], parent: Found | null, removed = false): Found[] =>
    (parent === null ? plannedTree(entry, shapes).top : parent.shape.children ?? []).map((sh) => foundOf(entry, sh, parent))
        .filter((f) => removed || !entry.removed(f.key))

/**
 *  The planned elements at the top level of a slide: those planned in the
 *  document that no group it forms took.
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @returns the elements, in op order
 */
export const topPlanned = (entry: SlidePlanEntry, shapes: ShapeInfo[]): PlannedElement[] => {
    const { grouped } = plannedTree(entry, shapes)
    return entry.elements.filter((e) => !grouped.has(e))
}

/**
 *  Whether an element lies in another one (or is it), as the regroups of
 *  the document leave them: an existing element by key, a planned one.
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @param el - the element
 *  @param of - the key of the element it may lie in
 *  @returns true for the element itself and what lies in it
 */
export const liesIn = (entry: SlidePlanEntry, shapes: ShapeInfo[], el: string | PlannedElement, of: string): boolean => {
    if (typeof el === "string" && keyWithin(el, of))
        return true
    let found: Found | null = allElements(entry, shapes).find((f) => typeof el === "string" ? f.key === el && plannedOf(f) === null
        : plannedOf(f) === el) ?? null
    for (; found !== null; found = found.parent)
        if (found.key === of)
            return true
    return false
}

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
    const path = addressPath(address)
    const last = path[path.length - 1] as string
    if (path.length === 1) {
        const planned = topPlanned(entry, shapes).find((e) => e.name !== null && nameMatches(e.name, last))
        if (planned !== undefined)
            return { kind: "planned", element: planned, parent: null }
    }
    const { list, parent } = candidates(entry, shapes, address)
    const matches = list.filter((f) => nameMatches(f.name, last))
    if (matches.length === 0)
        throw new PptcError("E_ADDR_NOTFOUND", parent === null ? `slide has no element named '${last}'`
            : `group '${parent.label}' has no element named '${last}'`, { available: list.map((f) => f.name) })
    if (matches.length > 1)
        throw new PptcError("E_ADDR_AMBIGUOUS", `'${addressText(address)}' matches ${matches.length} elements`,
            { candidates: matches.map((f) => f.name) })
    const found = matches[0] as Found
    const planned = plannedOf(found)
    return planned !== null ? { kind: "planned", element: planned, parent } : { kind: "existing", found }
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
 *  The existing elements in a group (and the planned ones it took), as
 *  the regroups of the document leave them -- the removed ones left out.
 *
 *  @param entry - the plan entry
 *  @param shapes - the slide's top-level shapes
 *  @param group - the group
 *  @returns the elements in it at every depth, a group before its children
 */
export const descendantsOf = (entry: SlidePlanEntry, shapes: ShapeInfo[], group: Found): Found[] =>
    siblings(entry, shapes, group).flatMap((f) => [ f, ...descendantsOf(entry, shapes, f) ])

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
    const parent = target.kind === "existing" ? target.found.parent : target.parent
    const others = [
        ...siblings(entry, shapes, parent).filter((f) => target.kind === "existing" ? f.key !== target.found.key
            : plannedOf(f) !== target.element).map((f) => f.name),
        ...parent !== null ? [] : topPlanned(entry, shapes).filter((e) => e.name !== null && (target.kind !== "planned" || e !== target.element))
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
