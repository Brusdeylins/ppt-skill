/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/inplace/repair: the repairs of the triggers engine/defects
**  detects -- duplicate and dead relationships, references to missing
**  relationships, duplicate shape ids, animations of missing shapes -- on
**  any part (slides, their notes and charts, layouts, masters, the
**  presentation). A dead reference takes down the smallest element that
**  keeps the XML schema-valid, and every repair names what it removed.
**  The animation removal is shared with the slide pass: shapes leaving a
**  slide take exactly their animation effects along.
*/

import type { Document, Element } from "@xmldom/xmldom"
import { ANIMATION_TARGETS, deadAnimationTargets, shapeIdsOf } from "../defects.js"
import { PartAllocator, RELS, relIs } from "../parts.js"
import { NS_A, childrenOf, elements, firstElement, inFallback, relRefs } from "../xml.js"
import { partBeyond, sequences, targetOf, timingOf, type PartCounts, type SequenceRef } from "../timing.js"
import type { Package } from "./package.js"

/**  the elements a shape tree is made of: the smallest unit a dead
     reference to its main content can take down  */
const SHAPES = [ "p:sp", "p:pic", "p:graphicFrame", "p:cxnSp", "p:grpSp", "p:contentPart" ]

/**  elements that only link or tag: they go alone  */
const LINKS = [ "a:hlinkClick", "a:hlinkHover", "a:hlinkMouseOver", "p:custData", "p:tags" ]

/**  elements whose references are all required (a SmartArt needs its four
     parts): one dead reference takes down the whole shape  */
const REQUIRED = [ "dgm:relIds" ]

/**  the nearest ancestor (or self) with one of the given names  */
const closest = (el: Element, names: string[]): Element | null => {
    for (let n: Element | null = el; n !== null && n.nodeType === 1; n = n.parentNode as Element | null)
        if (names.includes(n.nodeName))
            return n
    return null
}

/**  whether an element is still part of its document  */
const attached = (el: Element, root: Element): boolean => {
    for (let n: Element | null = el; n !== null; n = n.parentNode as Element | null)
        if (n === root)
            return true
    return false
}

/**
 *  Remove a shape; inside an `mc:AlternateContent` (OLE objects, SmartArt)
 *  the whole wrapper goes, so no fallback copy stays behind.
 *
 *  @param shape - the shape element
 */
export const removeShape = (shape: Element): void => {
    let doomed = shape
    for (let up = shape.parentNode as Element | null; up !== null && up.nodeName !== "p:spTree" && up.nodeName !== "p:grpSp";
        up = up.parentNode as Element | null)
        if (up.nodeName === "mc:AlternateContent")
            doomed = up
    doomed.parentNode?.removeChild(doomed)
}

/**  the time nodes of one animation effect, as PowerPoint marks them  */
const EFFECT_NODES = [ "clickEffect", "withEffect", "afterEffect" ]

/**  whether a time node is one animation effect: a `p:par` whose common
     time node carries a preset class or an effect node type  */
const isEffect = (node: Element): boolean => {
    const cTn = node.nodeName === "p:par" ? childrenOf(node).find((c) => c.nodeName === "p:cTn") ?? null : null
    return cTn !== null && (cTn.hasAttribute("presetClass") || EFFECT_NODES.includes(cTn.getAttribute("nodeType") ?? ""))
}

/**  the effect node type of an effect (`clickEffect`, `withEffect`, ...)  */
const nodeTypeOf = (par: Element): string | null =>
    childrenOf(par).find((c) => c.nodeName === "p:cTn")?.getAttribute("nodeType") ?? null

/**  the click group of a time node: the `p:par` directly in a sequence's
     time node list (main or interactive sequence), null outside one  */
const clickGroupOf = (node: Element): Element | null => {
    for (let n: Element | null = node; n !== null && n.nodeType === 1; n = n.parentNode as Element | null)
        if (n.nodeName === "p:par" && (n.parentNode?.parentNode?.parentNode as Element | null)?.nodeName === "p:seq")
            return n
    return null
}

/**  the smallest part of a slide's animations an element inside them takes
     along: its media node (a sound, a video), its effect, its interactive
     sequence (a shape trigger), else the whole timing  */
const animationUnit = (el: Element): Element | null => {
    for (let n: Element | null = el; n !== null && n.nodeType === 1; n = n.parentNode as Element | null)
        if ([ "p:audio", "p:video", "p:timing" ].includes(n.nodeName) || isEffect(n)
            || (n.nodeName === "p:seq" && childrenOf(n).find((c) => c.nodeName === "p:cTn")?.getAttribute("nodeType") === "interactiveSeq"))
            return n
    return null
}

/**  the effects in a subtree by their target shape and build group
     (`<spid>|<grpId>`), as the build list names them  */
const effectKeys = (scope: Element): string[] =>
    [ ...isEffect(scope) ? [ scope ] : [], ...elements(scope, "p:par").filter(isEffect) ].flatMap((par) => {
        const grp = childrenOf(par).find((c) => c.nodeName === "p:cTn")?.getAttribute("grpId") ?? ""
        return elements(par, "p:spTgt").map((t) => `${t.getAttribute("spid") ?? ""}|${grp}`)
    })

/**  remove a time node with the containers it leaves empty -- a click or
     effect group, a sequence, a media node, the slide's root time node and
     its list (a time node list must not be empty); an empty sub-list goes
     alone  */
const removeTimeNode = (node: Element): void => {
    for (let gone: Element | null = node; gone !== null;) {
        const list = gone.parentNode as Element | null
        list?.removeChild(gone)
        gone = null
        if (list === null || childrenOf(list).length > 0)
            break
        if (list.nodeName === "p:subTnLst" || list.nodeName === "p:tnLst")
            list.parentNode?.removeChild(list)
        else if (list.nodeName === "p:childTnLst") {
            const owner = list.parentNode?.parentNode as Element | null
            gone = owner?.nodeName === "p:cMediaNode" ? owner.parentNode as Element | null : owner
        }
    }
}

/**
 *  Remove parts of a slide's animations (as `animationUnit` finds them)
 *  with the time nodes they leave empty, the build entries of shapes that
 *  are gone and of removed effects no remaining effect keeps, and the
 *  timing when nothing is left of it. Everything else stays as it was.
 *
 *  @param timing - the slide's `p:timing`
 *  @param units - the parts to remove
 *  @param dead - whether a shape id is gone from the slide
 *  @returns the removed elements
 */
const removeAnimations = (timing: Element, units: Element[], dead: (spid: string) => boolean): Element[] => {
    const removed: Element[] = []
    const keys = new Set<string>()
    const clicked = new Set<Element>()
    for (const unit of units) {
        if (!attached(unit, timing))
            continue
        effectKeys(unit).forEach((key) => keys.add(key))
        const group = clickGroupOf(unit)
        if (group !== null && [ unit, ...elements(unit, "p:par") ].some((par) => isEffect(par) && nodeTypeOf(par) === "clickEffect"))
            clicked.add(group)
        removed.push(unit)
        if (unit === timing) {
            timing.parentNode?.removeChild(timing)
            return removed
        }
        removeTimeNode(unit)
    }

    /*  a click group whose click effect went starts with its first
        remaining effect: that one is the click effect now  */
    for (const group of clicked) {
        const first = attached(group, timing) ? elements(group, "p:par").find(isEffect) : undefined
        if (first !== undefined && nodeTypeOf(first) !== "clickEffect" && !elements(group, "p:par").some((par) =>
            isEffect(par) && nodeTypeOf(par) === "clickEffect"))
            childrenOf(first).find((c) => c.nodeName === "p:cTn")?.setAttribute("nodeType", "clickEffect")
    }
    const kept = new Set(effectKeys(timing))
    for (const bldLst of childrenOf(timing).filter((c) => c.nodeName === "p:bldLst")) {
        for (const bld of childrenOf(bldLst).filter((c) => ANIMATION_TARGETS.includes(c.nodeName))) {
            const spid = bld.getAttribute("spid") ?? ""
            const key = `${spid}|${bld.getAttribute("grpId") ?? ""}`
            if (dead(spid) || (keys.has(key) && !kept.has(key))) {
                bldLst.removeChild(bld)
                removed.push(bld)
            }
        }
        if (childrenOf(bldLst).length === 0)
            timing.removeChild(bldLst)
    }
    if (removed.length > 0 && !childrenOf(timing).some((c) => c.nodeName === "p:tnLst" || c.nodeName === "p:bldLst"))
        timing.parentNode?.removeChild(timing)
    return removed
}

/**
 *  Remove the animations of shapes that left a slide: exactly their
 *  effects, media nodes and shape triggers (with the groups and sequences
 *  they leave empty) and their build entries; the timing goes only when
 *  nothing is left of it, every other node keeps its bytes.
 *
 *  @param slide - the slide DOM (edited in place)
 *  @param dead - whether a shape id is gone from the slide
 *  @returns the relationship ids the removed animations referenced (a
 *           sound) -- unused unless something else references them
 */
export const dropAnimations = (slide: Document, dead: (spid: string) => boolean): string[] => {
    const refs: string[] = []
    for (const timing of elements(slide, "p:timing")) {
        const units = [ "p:spTgt", "p:inkTgt" ].flatMap((name) => elements(timing, name))
            .filter((t) => dead(t.getAttribute("spid") ?? "")).map(animationUnit).filter((u): u is Element => u !== null)
        for (const el of removeAnimations(timing, [ ...new Set(units) ], dead))
            refs.push(...relRefs(el).map((ref) => ref.attr.value))
    }
    return refs
}

/**
 *  Remove animation effects of a slide (anim.clear, anim.set replace):
 *  those of one sequence or of all, of one shape or of all -- a whole
 *  interactive sequence goes with its trigger; media nodes stay. The
 *  groups and sequences left empty go, the build entries no effect keeps,
 *  the timing when nothing is left of it; every other node keeps its
 *  bytes.
 *
 *  @param slide - the slide DOM (edited in place)
 *  @param seq - the sequence, null for all of them
 *  @param spid - the shape id of the effects' target, null for all
 *  @returns the relationship ids the removed effects referenced (a sound)
 */
export const clearAnimations = (slide: Document, seq: SequenceRef | null, spid: string | null): string[] => {
    const timing = timingOf(slide)
    if (timing === null)
        return []
    const units: Element[] = []
    for (const s of sequences(timing)) {
        if (seq !== null && (seq.kind === "main" ? s.trigger !== null : s.trigger !== seq.spid))
            continue
        if (spid === null && s.trigger !== null)
            units.push(s.seq)
        else
            units.push(...elements(s.cTn, "p:par").filter((par) => isEffect(par)
                && (spid === null || elements(par, "p:spTgt").some((t) => t.getAttribute("spid") === spid))))
    }
    return removeAnimations(timing, units, () => false).flatMap((el) => relRefs(el).map((ref) => ref.attr.value))
}

/**  one effect of a slide's timing: its sequence (the trigger's shape
     id, null: the main sequence), the shape id of its first target, its
     `p:par`  */
export interface EffectAt {
    seq: string | null
    spid: string | null
    par: Element
}

/**
 *  The effects of a slide's sequences in order (as the content guard
 *  lists them), for removals by position among a shape's effects of a
 *  sequence (`clearNth`): taken before the slide's steps change them.
 *
 *  @param slide - the slide DOM
 *  @returns the effects
 */
export const effectList = (slide: Document): EffectAt[] => {
    const timing = timingOf(slide)
    return timing === null ? [] : sequences(timing).flatMap(({ cTn, trigger }) => elements(cTn, "p:par").filter(isEffect)
        .map((par) => ({ seq: trigger, spid: elements(par, "p:spTgt")[0]?.getAttribute("spid") ?? null, par })))
}

/**
 *  Remove effects of a shape in one sequence by their positions among its
 *  effects there in a list taken before (`effectList`: the slide's input)
 *  -- those still on the slide; the groups and sequences left empty go,
 *  the build entries no effect keeps, the timing when nothing is left of
 *  it; every other node keeps its bytes.
 *
 *  @param slide - the slide DOM (edited in place)
 *  @param list - the effects as listed before
 *  @param seq - the sequence
 *  @param spid - the shape id of the effects' (first) target
 *  @param nth - the positions (0-based)
 *  @returns the relationship ids the removed effects referenced (a sound)
 */
export const clearNth = (slide: Document, list: EffectAt[], seq: SequenceRef, spid: string, nth: number[]): string[] => {
    const timing = timingOf(slide)
    if (timing === null)
        return []
    const units = list.filter((e) => e.spid === spid && (seq.kind === "main" ? e.seq === null : e.seq === seq.spid))
        .filter((_, k) => nth.includes(k)).map((e) => e.par)
    return removeAnimations(timing, units, () => false).flatMap((el) => relRefs(el).map((ref) => ref.attr.value))
}

/**
 *  Remove the effects on parts of a shape it no longer has (an op set its
 *  text or chart data): an effect on a paragraph range reaching past its
 *  last paragraph, on a series or category past its last one. The groups
 *  and sequences left empty go, the build entries no effect keeps, the
 *  timing when nothing is left of it; every other node keeps its bytes.
 *
 *  @param slide - the slide DOM (edited in place)
 *  @param spid - the shape id of the effects' target
 *  @param counts - the paragraphs, series and categories the shape has
 *  @returns the relationship ids the removed effects referenced (a sound)
 */
export const trimAnimations = (slide: Document, spid: string, counts: PartCounts): string[] => {
    const timing = timingOf(slide)
    if (timing === null)
        return []
    const units = elements(timing, "p:spTgt").filter((t) => t.getAttribute("spid") === spid && partBeyond(targetOf(t).part, counts))
        .map(animationUnit).filter((u): u is Element => u !== null && isEffect(u))
    return removeAnimations(timing, [ ...new Set(units) ], () => false).flatMap((el) => relRefs(el).map((ref) => ref.attr.value))
}

/**  what a dead reference takes down -- the first rule that applies
     decides; `with` replaces the doomed element where the schema needs
     one, `remove` removes it where more goes along  */
type Scope = { doomed: Element, what: string, with?: (doc: Document) => Element, remove?: () => void }
const SCOPES: ((el: Element) => Scope | null)[] = [
    /*  a link or tag goes alone  */
    (el) => LINKS.includes(el.nodeName) ? { doomed: el, what: "a link" } : null,

    /*  an animation referencing a missing sound goes: its media node, else
        its effect, its interactive sequence, else the whole timing  */
    (el) => {
        const timing = closest(el, [ "p:timing" ])
        const unit = timing === null ? null : animationUnit(el)
        return timing === null || unit === null ? null : {
            doomed: unit, what: unit === timing ? "the animations" : "an animation",
            remove: () => void removeAnimations(timing, [ unit ], () => false)
        }
    },

    /*  a dead fallback goes, its choice stays  */
    (el) => { const f = closest(el, [ "mc:Fallback" ]); return f === null ? null : { doomed: f, what: "a fallback" } },

    /*  an extension (e.g. the SVG of a picture) goes, its owner stays  */
    (el) => { const x = closest(el, [ "a:ext", "p:ext" ]); return x === null ? null : { doomed: x, what: "an extension" } },

    /*  a transition sound goes with its sound action  */
    (el) => { const s = closest(el, [ "p:sndAc" ]); return s === null ? null : { doomed: s, what: "a transition sound" } },

    /*  a picture bullet goes, the text keeps its default bullet  */
    (el) => { const b = closest(el, [ "a:buBlip" ]); return b === null ? null : { doomed: b, what: "a picture bullet" } },

    /*  a picture fill of a background, shape, group, cell or text goes;
        the layout's background or the default fill shows again -- in a
        theme's fill style list (which needs its three entries) or a table
        style it becomes a plain fill  */
    (el) => {
        const fill = el.nodeName === "a:blip" && (el.parentNode as Element | null)?.nodeName === "a:blipFill" ? el.parentNode as Element : null
        if (fill === null)
            return null
        const holder = fill.parentNode as Element | null
        if (holder?.nodeName === "p:bgPr")
            return { doomed: holder.parentNode as Element, what: "a background picture" }
        if (holder?.nodeName === "a:fillStyleLst" || holder?.nodeName === "a:bgFillStyleLst")
            return { doomed: fill, what: "a picture fill style", with: (doc) => {
                const solid = doc.createElementNS(NS_A, "a:solidFill")
                const clr = doc.createElementNS(NS_A, "a:schemeClr")
                clr.setAttribute("val", "phClr")
                solid.appendChild(clr)
                return solid
            } }
        if (holder?.nodeName === "a:fill")
            return { doomed: fill, what: "a picture fill", with: (doc) => doc.createElementNS(NS_A, "a:noFill") }
        return { doomed: fill, what: "a picture fill" }
    }
]

/**  what a repair did: the removals it names, and the relationships only
     removed content used (legitimately gone content for the guard)  */
export interface Repair {
    /**  what was repaired, human-readable  */
    actions: string[]
    /**  relationship ids no element references any more  */
    released: string[]
}

/**  drop what references a relationship the part does not have (rules
     above; a dead attribute next to a valid reference goes alone; anything
     else takes down its smallest shape, or outside shapes itself)  */
const dropDangling = (doc: Document, rels: Document): Repair => {
    const root = doc.documentElement
    if (root === null)
        return { actions: [], released: [] }
    const ids = new Set(elements(rels, "Relationship").map((r) => r.getAttribute("Id") ?? ""))
    const dropped: string[] = []
    const candidates = new Set<string>()
    const take = (doomed: Element): void => {
        for (const ref of relRefs(doomed))
            if (ids.has(ref.attr.value))
                candidates.add(ref.attr.value)
    }
    for (const { el, attr } of relRefs(root).filter((ref) => ref.attr.value !== "" && !ids.has(ref.attr.value))) {
        if (!attached(el, root))
            continue
        const kept = relRefs(el).some((ref) => ref.el === el && ref.attr !== attr && ids.has(ref.attr.value))
        if (el === root || (kept && !REQUIRED.includes(el.nodeName))) {
            el.removeAttributeNode(attr)
            dropped.push(`the reference ${attr.name}="${attr.value}"`)
            continue
        }
        const scope = REQUIRED.includes(el.nodeName) ? null : SCOPES.map((rule) => rule(el)).find((s) => s !== null) ?? null
        if (scope !== null) {
            take(scope.doomed)
            if (scope.remove !== undefined)
                scope.remove()
            else if (scope.with !== undefined)
                scope.doomed.parentNode?.replaceChild(scope.with(doc), scope.doomed)
            else
                scope.doomed.parentNode?.removeChild(scope.doomed)
            dropped.push(scope.what)
            continue
        }
        const shape = closest(el, SHAPES)
        if (shape !== null) {
            dropped.push(`the shape '${firstElement(shape, "p:cNvPr")?.getAttribute("name") ?? ""}'`)
            take(shape)
            removeShape(shape)
        }
        else {
            dropped.push(`<${el.nodeName}>`)
            take(el)
            el.parentNode?.removeChild(el)
        }
    }
    const still = new Set(relRefs(root).map((ref) => ref.attr.value))
    return { actions: dropped, released: [ ...candidates ].filter((id) => !still.has(id)) }
}

/**  make cNvPr shape ids unique within a slide (duplicates trigger repair);
     an `mc:Fallback` repeats the ids of its choice by design. The first
     shape of an id keeps it, so the animations naming it stay with it
     @returns whether an id changed  */
const uniquifyShapeIds = (slide: Document): boolean => {
    const nextId = PartAllocator.shapeIds(slide)
    const seen = new Set<string>()
    let changed = false
    for (const el of elements(slide, "p:cNvPr").filter((e) => !inFallback(e))) {
        const id = el.getAttribute("id") ?? "0"
        if (seen.has(id)) {
            el.setAttribute("id", String(nextId()))
            changed = true
        }
        else
            seen.add(id)
    }
    return changed
}

/**
 *  Repair the relationships of a part: duplicate ids keep their first
 *  occurrence, dead internal targets go; rels only removed shapes used
 *  (`unused`, unless the XML still references them) and the drawings of
 *  removed SmartArt (`forced`) go as well.
 *
 *  @param pkg - the deck package
 *  @param part - the owning part
 *  @param doc - its DOM, null for a non-XML part
 *  @param rels - its relationships (edited in place)
 *  @param unused - ids only removed shapes used
 *  @param forced - ids to drop unless still referenced
 *  @returns the ids of the dropped relationships
 */
export const repairRels = (pkg: Package, part: string, doc: Document | null, rels: Document,
    unused: Set<string> = new Set(), forced: Set<string> = new Set()): string[] => {
    const root = doc?.documentElement ?? null
    const referenced = new Set(root === null ? [] : relRefs(root).map((ref) => ref.attr.value))
    const seen = new Set<string>()
    const dropped: string[] = []
    for (const rel of pkg.targets(part, rels)) {
        const { el, id, target } = rel
        const dead = target !== null && !pkg.has(target)
        const stale = (forced.has(id) || (unused.has(id) && !relIs(rel, RELS.implicit))) && !referenced.has(id)
        if (seen.has(id) || dead || stale) {
            el.parentNode?.removeChild(el)
            dropped.push(id)
        }
        seen.add(id)
    }
    return dropped
}

/**
 *  Drop the references to missing relationships of a part and the
 *  animations of missing shapes of a slide, then the relationships only
 *  the dropped content used, and renumber duplicate shape ids of a slide.
 *
 *  @param pkg - the deck package
 *  @param part - the part
 *  @param doc - its DOM (edited in place)
 *  @param rels - its relationships (edited in place)
 *  @returns what was repaired
 */
export const repairContent = (pkg: Package, part: string, doc: Document, rels: Document): Repair => {
    const dropped = dropDangling(doc, rels)
    const actions = dropped.actions.map((what) => `removed ${what}`)
    const released = [ ...dropped.released ]

    /*  the animations of shapes the slide does not have (any more)  */
    const slide = doc.documentElement?.nodeName === "p:sld" ? doc.documentElement : null
    const missing = slide === null ? [] : deadAnimationTargets(doc)
    if (slide !== null && missing.length > 0) {
        const ids = shapeIdsOf(doc)
        const refs = dropAnimations(doc, (spid) => !ids.has(spid))
        const still = new Set(relRefs(slide).map((ref) => ref.attr.value))
        const valid = new Set(elements(rels, "Relationship").map((r) => r.getAttribute("Id") ?? ""))
        released.push(...[ ...new Set(refs) ].filter((id) => valid.has(id) && !still.has(id) && !released.includes(id)))
        actions.push(`removed the animations of missing shape ids ${missing.join(",")}`)
    }
    repairRels(pkg, part, doc, rels, new Set(), new Set(released))
    if (slide !== null && uniquifyShapeIds(doc))
        actions.push("renumbered duplicate shape ids")
    return { actions, released }
}

/**
 *  Repair a part carrying repair triggers (engine/defects): duplicate and
 *  dead relationships go, what references a missing relationship goes,
 *  the animations of missing shapes of a slide go, duplicate shape ids of
 *  a slide are renumbered.
 *
 *  @param pkg - the deck package
 *  @param part - the part to repair (a slide's notes or chart, a layout, a
 *                master, the presentation, "" for the package rels, ...)
 *  @returns what was repaired
 */
export const repairPart = async (pkg: Package, part: string): Promise<Repair> => {
    const rels = await pkg.rels(part)
    const doc = /\.xml$/.test(part) ? await pkg.xml(part) : null
    const dropped = repairRels(pkg, part, doc, rels)
    const repaired = doc === null ? { actions: [], released: [] } : repairContent(pkg, part, doc, rels)
    if (dropped.length > 0 || repaired.released.length > 0)
        pkg.writeRels(part, rels)
    if (doc !== null && repaired.actions.length > 0)
        pkg.write(part, doc)
    return {
        actions: [ ...dropped.length > 0 ? [ `dropped relationships ${dropped.join(",")}` ] : [], ...repaired.actions ],
        released: repaired.released
    }
}
