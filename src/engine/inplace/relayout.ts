/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/inplace/relayout: the layout change of one slide DOM, as the
**  planner decided it (core/ops/relayout): each top-level placeholder is
**  retargeted to the new layout's (type and idx; its frame dropped, so it
**  inherits the new one, or written and a picture re-cropped), kept
**  without counterpart (its frame written from the old layout) or removed;
**  the new layout's placeholders the slide lacks are cloned from it empty;
**  the slide's layout relationship points at the new layout.
*/

import type { Document, Element } from "@xmldom/xmldom"
import { PptcError } from "../../infra/errors.js"
import type { PlannedRelayout, RelayoutAction } from "../../core/ops/registry.js"
import { fitImage, imageSize, type ImageFit, type ImageSize } from "../image-size.js"
import { PartAllocator, relTarget } from "../parts.js"
import { emptyPlaceholder } from "../seed.js"
import { NS_R, elements, firstElement } from "../xml.js"
import { boxOf, fitToFrame, setFrame, transformOf } from "./edits.js"
import type { Package } from "./package.js"

/**  the top-level placeholders of a slide in document order (shapes,
     pictures and graphic frames), as the reader lists them  */
const placeholders = (slide: Document): Element[] => {
    const out: Element[] = []
    for (let n = firstElement(slide, "p:spTree")?.firstChild ?? null; n !== null; n = n.nextSibling)
        if (n.nodeType === 1 && [ "p:sp", "p:pic", "p:graphicFrame" ].includes(n.nodeName)
            && firstElement(n as Element, "p:ph") !== null)
            out.push(n as Element)
    return out
}

/**  the placeholder of a layout with the given idx  */
const layoutPlaceholder = (layout: Document, idx: number): Element | null =>
    elements(layout, "p:sp").find((sp) => {
        const ph = firstElement(sp, "p:ph")
        return ph !== null && Number(ph.getAttribute("idx") ?? "0") === idx
    }) ?? null

/**  how a picture takes its frame now: contained (a negative inset),
     cropped (a positive one), stretched (none, the image's aspect not the
     frame's), else cropped  */
const fitOf = (pic: Element, size: ImageSize | null): ImageFit => {
    const srcRect = firstElement(pic, "a:srcRect")
    const insets = srcRect === null ? [] : [ "l", "t", "r", "b" ].map((a) => Number(srcRect.getAttribute(a) ?? "0"))
    if (insets.some((v) => v < 0))
        return "contain"
    if (insets.some((v) => v > 0))
        return "crop"
    const box = boxOf(transformOf(pic))
    return box !== null && fitImage(box, size, "crop") !== null ? "stretch" : "crop"
}

/**  the pixel size of a picture's image, null when unknown  */
const pictureSize = async (pkg: Package, part: string, rels: Document, pic: Element): Promise<ImageSize | null> => {
    const embed = firstElement(pic, "a:blip")?.getAttributeNS(NS_R, "embed") ?? ""
    const target = pkg.targets(part, rels).find((t) => t.id === embed)?.target ?? null
    const file = target === null ? null : pkg.zip.file(target)
    return file === null || file === undefined ? null : imageSize(await file.async("nodebuffer"))
}

/**  give a placeholder the type and idx of the action, and -- when it
     takes a layout placeholder -- that one's orientation and size hint  */
const setPlaceholder = (shape: Element, action: RelayoutAction, source: Element | null): void => {
    const ph = firstElement(shape, "p:ph") as Element
    if (action.type === "obj")
        ph.removeAttribute("type")
    else
        ph.setAttribute("type", action.type)
    if (action.idx === 0)
        ph.removeAttribute("idx")
    else
        ph.setAttribute("idx", String(action.idx))
    if (action.action !== "retarget")
        return
    const model = source === null ? null : firstElement(source, "p:ph")
    for (const attr of [ "orient", "sz" ]) {
        const value = model?.getAttribute(attr) ?? null
        if (value === null || value === "")
            ph.removeAttribute(attr)
        else
            ph.setAttribute(attr, value)
    }
    ph.removeAttribute("hasCustomPrompt")
}

/**  what the layout changes did: the placeholders they removed and those
     they cloned from a layout (with that layout part)  */
export interface Relayouted {
    removed: Element[]
    created: { shape: Element, layout: string }[]
}

/**
 *  Apply the planned layout changes of a slide to its DOM and point its
 *  layout relationship at the last new layout.
 *
 *  @param pkg - the deck package
 *  @param part - the slide part
 *  @param slide - the slide DOM (changed in place)
 *  @param rels - the slide's relationships (changed in place)
 *  @param steps - the planned layout changes in op order
 *  @param layouts - the deck's layout parts by layout index
 *  @returns the removed placeholders and the cloned ones
 *  @throws PptcError E_TEMPLATE for a missing layout, E_ENGINE when the
 *          slide's placeholders differ from the plan's
 */
export const applyRelayout = async (pkg: Package, part: string, slide: Document, rels: Document,
    steps: PlannedRelayout[], layouts: string[]): Promise<Relayouted> => {
    const removed: Element[] = []
    const created: { shape: Element, layout: string }[] = []
    let layoutPart: string | null = null
    for (const step of steps) {
        layoutPart = layouts[step.layoutIndex] ?? null
        if (layoutPart === null || !pkg.has(layoutPart))
            throw new PptcError("E_TEMPLATE", `the deck has no layout ${step.layoutIndex}`)
        const layout = await pkg.xml(layoutPart)
        const shapes = placeholders(slide)
        if (shapes.length !== step.actions.length
            || step.actions.some((a, i) => firstElement(shapes[i] as Element, "p:cNvPr")?.getAttribute("name") !== a.name))
            throw new PptcError("E_ENGINE", `slide ${part}: its placeholders differ from the planned layout change`)
        for (const [ i, action ] of step.actions.entries()) {
            const shape = shapes[i] as Element
            if (action.action === "keep")
                continue
            if (action.action === "remove") {
                shape.parentNode?.removeChild(shape)
                removed.push(shape)
                continue
            }
            setPlaceholder(shape, action, layoutPlaceholder(layout, action.idx))
            if (action.rename !== undefined)
                firstElement(shape, "p:cNvPr")?.setAttribute("name", action.rename)
            if (action.frame === "inherit") {
                const xfrm = transformOf(shape)
                if (xfrm !== null && shape.nodeName === "p:sp")
                    xfrm.parentNode?.removeChild(xfrm)
            }
            else if (action.frame !== null && shape.nodeName === "p:pic") {
                /*  the picture keeps how it took its frame, cut anew  */
                const size = await pictureSize(pkg, part, rels, shape)
                const fit = fitOf(shape, size)
                setFrame(shape, action.frame)
                fitToFrame(shape, size, fit)
            }
            else if (action.frame !== null)
                setFrame(shape, action.frame)
        }
        const spTree = firstElement(slide, "p:spTree")
        for (const { idx, name } of step.create) {
            const source = layoutPlaceholder(layout, idx)
            if (source === null || spTree === null)
                throw new PptcError("E_ENGINE", `slide ${part}: layout ${layoutPart} has no placeholder idx ${idx}`)
            const clone = slide.importNode(source, true) as Element
            emptyPlaceholder(clone, name)
            /*  it inherits its frame from the layout (so a later layout
                change moves it along)  */
            const xfrm = transformOf(clone)
            if (xfrm !== null)
                xfrm.parentNode?.removeChild(xfrm)
            firstElement(clone, "p:cNvPr")?.setAttribute("id", String(PartAllocator.shapeIds(slide)()))
            spTree.insertBefore(clone, elements(spTree, "p:extLst").find((el) => el.parentNode === spTree) ?? null)
            created.push({ shape: clone, layout: layoutPart })
        }
    }

    /*  the slide's layout relationship takes the new layout  */
    if (layoutPart !== null) {
        const [ own, ...extra ] = pkg.targets(part, rels).filter((t) => t.kind === "slideLayout")
        if (own === undefined)
            throw new PptcError("E_ENGINE", `slide ${part}: no layout relationship`)
        own.el.setAttribute("Target", relTarget(part, layoutPart))
        for (const t of extra)
            t.el.parentNode?.removeChild(t.el)
    }
    return { removed, created }
}
