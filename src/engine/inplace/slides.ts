/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/inplace/slides: everything the in-place engine does to ONE slide.
**  A touched slide is parsed once, its plan entry's steps (a layout
**  change, text.replace, removals, text, pictures, el.set edits,
**  background, footer band, notes, generated elements, the stacking
**  order) are replayed on its DOM in order, one handler per step kind,
**  then hyperlinks, visibility, the transition and repairs follow, and it
**  is serialized once. New slides are created from the deck's own layout
**  part.
*/

import { readFileSync } from "node:fs"
import path from "node:path"
import type { Document, Element } from "@xmldom/xmldom"
import { PptcError } from "../../infra/errors.js"
import { inchToEmu, type Frame } from "../../core/model.js"
import { BAND_TYPES, elementKey, keyPath, type AnimElement, type BandType, type PlannedAnimSeq, type PlannedAnimStep, type PlannedElement,
    type PlannedReplace, type SlidePlanEntry, type SlideStep, type StepOf } from "../../core/ops/registry.js"
import { findEffect } from "../../core/anim/effects.js"
import { appendEffects, readTiming, type EffectSpec, type ReadEffect, type SequenceRef } from "../timing.js"
import { writeTransition } from "../transition.js"
import type { RichText, SchemeColor, ZOrder } from "../../schema/payloads.js"
import { notesOwner, shapeIdsOf } from "../defects.js"
import { EMPTY_RELS, PartAllocator, REL, relTarget, relsPartOf } from "../parts.js"
import { fitImage, imageSize, type Box, type ImageFit, type ImageSize } from "../image-size.js"
import { slideFromLayout } from "../seed.js"
import { digestBytes, type PictureShown } from "../guard.js"
import { HLINK_ATTR, notesListStyle, placeholderListStyle, setBodyText, setDateField, setShapeText, type ListStyle } from "../text.js"
import { NS_A, NS_P, NS_R, childrenOf, elements, firstElement, paragraphText, parseXml, relRefs, xmlEscape } from "../xml.js"
import type { Package } from "./package.js"
import { clearAnimations, clearNth, dropAnimations, effectList, removeShape, repairContent, repairRels, trimAnimations, type EffectAt,
    type Repair } from "./repair.js"
import type { Generated } from "./transplant.js"
import { applyEdit, replaceExisting, replaceInSmartArt, replaceNotes, type ImageSwap } from "./edits.js"
import { applyRelayout } from "./relayout.js"
import { setChartData, type ChartDataDone } from "./chart-data.js"
import { childFramePatch, dropGlue, glueConnector, inheritedXfrm, makeConnector, refitGroups, routeGlued, type GlueEnd,
    type Inherited } from "./connectors.js"
import { chainOf, shapeChildren, slideBoxOf, xfrmOf } from "../xfrm.js"
import { slideFrame, textBox, type Point, type TextLayout } from "../../core/geometry.js"
import { PROMPT_BOX_PREFIX } from "../../core/ops/elements.js"
import { motionPath, type Offsets } from "./motion.js"
import { groupShapes, ungroupShape } from "./groups.js"
import { backgroundRefs, writeBackground } from "../background.js"

/**  is the shape the placeholder with the given idx  */
const isPlaceholder = (idx: number) => (shape: Element): boolean => {
    const ph = firstElement(shape, "p:ph")
    return ph !== null && Number(ph.getAttribute("idx") ?? "0") === idx
}

/**  is the shape a top-level shape of the slide (what el.* addresses)  */
const isTopLevel = (shape: Element): boolean =>
    (shape.parentNode as Element | null)?.nodeName === "p:spTree"

/**  the shape owning a `p:cNvPr` (its grandparent)  */
const shapeOf = (cNvPr: Element): Element => cNvPr.parentNode?.parentNode as Element

/**  the first shape of a name that `pick` accepts -- names may repeat, so a
     textbox named like a placeholder must never be edited instead of it  */
const findShape = (slide: Document, name: string, pick: (shape: Element) => boolean): Element | null =>
    elements(slide, "p:cNvPr").map(shapeOf).find((shape) =>
        firstElement(shape, "p:cNvPr")?.getAttribute("name") === name && pick(shape)) ?? null

/**  the shapes of a shape tree, in stacking order (back to front): every
     child but the group's own properties and extension list  */
const stacked = (spTree: Element): Element[] => {
    const out: Element[] = []
    for (let n = spTree.firstChild; n !== null; n = n.nextSibling)
        if (n.nodeType === 1 && ![ "p:nvGrpSpPr", "p:grpSpPr", "p:extLst" ].includes(n.nodeName))
            out.push(n as Element)
    return out
}

/**
 *  Move a top-level shape in the stacking order of its slide: to the
 *  front (before the tree's extension list), to the back (right after the
 *  tree's group properties), or one shape forward or backward.
 *
 *  @param shape - the shape (a child of `p:spTree`)
 *  @param zOrder - where it goes
 */
export const moveShape = (shape: Element, zOrder: ZOrder): void => {
    const spTree = shape.parentNode as Element | null
    if (spTree === null)
        return
    const order = stacked(spTree)
    const at = order.indexOf(shape)
    let before: Element | null
    switch (zOrder) {
        case "front":
            before = elements(spTree, "p:extLst").find((el) => el.parentNode === spTree) ?? null
            break
        case "back":
            before = order[0] ?? null
            break
        case "forward":
            if (at < 0 || at === order.length - 1)
                return
            before = (order[at + 1] as Element).nextSibling as Element | null
            break
        case "backward":
            if (at <= 0)
                return
            before = order[at - 1] as Element
            break
    }
    if (before !== shape)
        spTree.insertBefore(shape, before)
}

/**  set `show="0"` on the slide root for a hidden slide, clear it otherwise  */
const setSlideVisibility = (slide: Document, hidden: boolean): void => {
    const root = slide.documentElement
    if (root === null)
        return
    const current = root.getAttribute("show")
    if (hidden && current !== "0" && current !== "false")
        root.setAttribute("show", "0")
    else if (!hidden && root.hasAttribute("show"))
        root.removeAttribute("show")
}

/**
 *  Give a slide relationships of its own for the references a content
 *  cloned from its layout carries (a picture fill, a hyperlink): the
 *  layout's ids mean nothing on the slide.
 *
 *  @param pkg - the deck package
 *  @param part - the slide part
 *  @param rels - the slide's relationships (edited in place)
 *  @param layoutPart - the layout part the content comes from
 *  @param scope - the cloned content (changed in place)
 *  @returns the image parts the slide now relates to
 */
const adoptLayoutRels = async (pkg: Package, part: string, rels: Document, layoutPart: string, scope: Element): Promise<string[]> => {
    const layoutRels = new Map(pkg.targets(layoutPart, await pkg.rels(layoutPart)).map((t) => [ t.id, t ]))
    const ids = new Map<string, string>()
    const images: string[] = []
    for (const { el, attr } of relRefs(scope)) {
        const rel = layoutRels.get(attr.value)
        if (rel !== undefined && !ids.has(attr.value)) {
            ids.set(attr.value, pkg.addRel(rels, rel.type,
                rel.target === null ? rel.el.getAttribute("Target") ?? "" : relTarget(part, rel.target),
                rel.target === null))
            if (rel.kind === "image" && rel.target !== null)
                images.push(rel.target)
        }
        const id = ids.get(attr.value)
        if (id !== undefined)
            el.setAttributeNS(NS_R, attr.name, id)
    }
    return images
}

/**  the shape ids that left a slide with removed shapes (a group's
     included): those no shape still on the slide carries  */
const goneIds = (slide: Document, removed: Element[]): string[] => {
    const present = shapeIdsOf(slide)
    return removed.flatMap((shape) => elements(shape, "p:cNvPr")).map((el) => el.getAttribute("id") ?? "")
        .filter((id) => !present.has(id))
}

/**  the slide's own placeholders of a footer-band type  */
const bandShapes = (slide: Document, type: BandType): Element[] =>
    elements(slide, "p:sp").filter((sp) => firstElement(sp, "p:ph")?.getAttribute("type") === type)

/**
 *  Set a footer-band placeholder of a slide: remove the slide's own, then
 *  (unless `content` is false) clone the layout's with its relationships --
 *  the footer with the given text, the slide number and date with their
 *  field -- in front (the copies of one pass in the order footer, slide
 *  number, date, as `BAND_TYPES` lists them). Without such a
 *  placeholder on the layout, the slide keeps its own (shown means
 *  present, never removed), a footer text goes into it.
 *
 *  @param pkg - the deck package
 *  @param part - the slide part
 *  @param slide - the slide DOM
 *  @param rels - the slide's relationships
 *  @param layoutPart - the slide's layout part, null when unknown
 *  @param type - the placeholder type
 *  @param content - the footer text, true to show the layout's content,
 *                   false to remove the placeholder
 *  @param lang - the language of the footer text
 *  @param copies - the layout's copies the pass put in so far, by type
 *  @returns the image parts the slide now relates to (layout content), the
 *           image parts the removed placeholder showed, the relationship
 *           ids it referenced, the shape ids that left the slide with it
 *           and the layout's copy (null when none came)
 */
const setBandPlaceholder = async (pkg: Package, part: string, slide: Document, rels: Document, layoutPart: string | null,
    type: BandType, content: string | boolean, lang: string, copies: Map<BandType, Element>): Promise<{ images: string[],
    removed: string[], refs: string[], gone: string[], clone: Element | null }> => {
    const refs: string[] = []
    const spTree = firstElement(slide, "p:spTree")
    if (spTree === null)
        return { images: [], removed: [], refs, gone: [], clone: null }
    const source = content === false || layoutPart === null || !pkg.has(layoutPart) ? undefined
        : elements(await pkg.xml(layoutPart), "p:sp").find((sp) => firstElement(sp, "p:ph")?.getAttribute("type") === type)

    /*  none on the layout: the slide's own stays, with the footer text  */
    if (content !== false && source === undefined) {
        if (typeof content === "string")
            for (const txBody of bandShapes(slide, type).map((sp) => firstElement(sp, "p:txBody")))
                if (txBody !== null)
                    setBodyText(txBody, content, false, lang, false, true)
        return { images: [], removed: [], refs, gone: [], clone: null }
    }
    const old = bandShapes(slide, type)
    for (const sp of old) {
        refs.push(...relRefs(sp).map((ref) => ref.attr.value))
        sp.parentNode?.removeChild(sp)
    }

    /*  before the layout's copy takes a fresh id, which may be the old one  */
    const gone = goneIds(slide, old)
    const removed = pkg.targets(part, rels).filter((t) => t.kind === "image" && t.target !== null && refs.includes(t.id))
        .map((t) => t.target as string)
    if (source === undefined || layoutPart === null)
        return { images: [], removed, refs, gone, clone: null }
    const clone = slide.importNode(source, true) as Element
    firstElement(clone, "p:cNvPr")?.setAttribute("id", String(PartAllocator.shapeIds(slide)()))
    const txBody = firstElement(clone, "p:txBody")

    /*  the footer text as the deck's text; the layout's own content (the
        slide-number or date field, a footer text) takes the deck language  */
    if (typeof content === "string" && txBody !== null)
        setBodyText(txBody, content, false, lang, false, true)
    else
        for (const props of [ ...elements(clone, "a:rPr"), ...elements(clone, "a:endParaRPr") ])
            props.setAttribute("lang", lang)
    const images = await adoptLayoutRels(pkg, part, rels, layoutPart, clone)

    /*  in front, the copies of one pass in the order footer, slide
        number, date  */
    const later = [ ...copies ].filter(([ band, copy ]) => BAND_TYPES.indexOf(band) > BAND_TYPES.indexOf(type)
        && copy.parentNode === spTree).map(([ , copy ]) => copy)
    const anchor = stacked(spTree).find((shape) => later.includes(shape))
        ?? elements(spTree, "p:extLst").find((el) => el.parentNode === spTree) ?? null
    spTree.insertBefore(clone, anchor)
    return { images, removed, refs, gone, clone }
}

/**  the frame of a shape's own `a:xfrm` in EMU, null when it has none  */
const xfrmBox = (xfrm: Element | null): Box | null => {
    const off = xfrm === null ? null : firstElement(xfrm, "a:off")
    const ext = xfrm === null ? null : firstElement(xfrm, "a:ext")
    if (off === null || ext === null)
        return null
    const box = { x: Number(off.getAttribute("x")), y: Number(off.getAttribute("y")),
        w: Number(ext.getAttribute("cx")), h: Number(ext.getAttribute("cy")) }
    return Object.values(box).every(Number.isFinite) ? box : null
}

/**
 *  Replace an empty picture placeholder with a picture shape. The image
 *  takes the placeholder frame by its fit -- the frame itself never
 *  changes: cropped centered (positive `a:srcRect`, as PowerPoint does),
 *  contained whole and centered with the rest of the frame empty
 *  (negative `a:srcRect`, the Fit of PowerPoint's Crop menu), or
 *  stretched; an unknown image size or frame stretches.
 *
 *  @param slide - the slide DOM
 *  @param rid - the image relationship id
 *  @param phIdx - the picture placeholder's idx
 *  @param frame - the layout's placeholder frame in inches, if known
 *  @param size - the image's pixel size, null when unknown
 *  @param fit - how the image takes the frame
 *  @param focus - a crop's focus (the point of the image kept visible),
 *                 null for the centre
 *  @returns false when the slide has no such empty placeholder
 */
const fillPicturePlaceholder = (slide: Document, rid: string, phIdx: number, frame: Frame | undefined,
    size: ImageSize | null, fit: ImageFit, focus: { x: number, y: number } | null = null): boolean => {
    /*  a content placeholder takes a picture too (a layout change may
        have made the picture placeholder one)  */
    const sp = elements(slide, "p:sp").find((s) => {
        const ph = firstElement(s, "p:ph")
        const type = ph?.getAttribute("type") ?? "obj"
        return ph !== null && (type === "pic" || type === "obj") && Number(ph.getAttribute("idx") ?? "0") === phIdx
    })
    if (sp === undefined)
        return false
    const cNvPr = firstElement(sp, "p:cNvPr")
    const ph = firstElement(sp, "p:ph") as Element
    const xfrm = frame === undefined ? firstElement(sp, "a:xfrm") : null
    const box = frame !== undefined
        ? { x: inchToEmu(frame.x), y: inchToEmu(frame.y), w: inchToEmu(frame.w), h: inchToEmu(frame.h) }
        : xfrmBox(xfrm)
    const crop = box === null ? null : fitImage(box, size, fit, focus)

    const pic = slide.createElementNS(NS_P, "p:pic")
    const nvPicPr = slide.createElementNS(NS_P, "p:nvPicPr")
    const newCNvPr = slide.createElementNS(NS_P, "p:cNvPr")
    newCNvPr.setAttribute("id", cNvPr?.getAttribute("id") ?? "99")
    newCNvPr.setAttribute("name", cNvPr?.getAttribute("name") ?? `Picture ${phIdx}`)
    const cNvPicPr = slide.createElementNS(NS_P, "p:cNvPicPr")
    const picLocks = slide.createElementNS(NS_A, "a:picLocks")
    picLocks.setAttribute("noChangeAspect", "1")
    cNvPicPr.appendChild(picLocks)
    const nvPr = slide.createElementNS(NS_P, "p:nvPr")
    nvPr.appendChild(slide.importNode(ph, true))
    nvPicPr.appendChild(newCNvPr)
    nvPicPr.appendChild(cNvPicPr)
    nvPicPr.appendChild(nvPr)
    pic.appendChild(nvPicPr)

    const blipFill = slide.createElementNS(NS_P, "p:blipFill")
    const blip = slide.createElementNS(NS_A, "a:blip")
    blip.setAttributeNS(NS_R, "r:embed", rid)
    blipFill.appendChild(blip)
    if (crop !== null) {
        const srcRect = slide.createElementNS(NS_A, "a:srcRect")
        for (const [ side, value ] of Object.entries(crop))
            if (value !== 0)
                srcRect.setAttribute(side, String(value))
        blipFill.appendChild(srcRect)
    }
    const stretch = slide.createElementNS(NS_A, "a:stretch")
    stretch.appendChild(slide.createElementNS(NS_A, "a:fillRect"))
    blipFill.appendChild(stretch)
    pic.appendChild(blipFill)

    /*  the placeholder's frame: the layout's, else the slide's own  */
    const spPr = slide.createElementNS(NS_P, "p:spPr")
    if (box !== null && frame !== undefined) {
        const xf = slide.createElementNS(NS_A, "a:xfrm")
        const off = slide.createElementNS(NS_A, "a:off")
        off.setAttribute("x", String(box.x))
        off.setAttribute("y", String(box.y))
        const ext = slide.createElementNS(NS_A, "a:ext")
        ext.setAttribute("cx", String(box.w))
        ext.setAttribute("cy", String(box.h))
        xf.appendChild(off)
        xf.appendChild(ext)
        spPr.appendChild(xf)
    }
    else if (xfrm !== null)
        spPr.appendChild(slide.importNode(xfrm, true))
    pic.appendChild(spPr)

    sp.parentNode?.replaceChild(pic, sp)
    return true
}

/**  the placeholders of a notes slide in PowerPoint's order: the slide
     image, the notes body and the slide number  */
const NOTES_PLACEHOLDERS = [
    { type: "sldImg", name: "Slide Image Placeholder", locks: "<a:spLocks noGrp=\"1\" noRot=\"1\" noChangeAspect=\"1\"/>",
        fallback: "<p:ph type=\"sldImg\"/>" },
    { type: "body", name: "Notes Placeholder", locks: "<a:spLocks noGrp=\"1\"/>", fallback: "<p:ph type=\"body\" idx=\"1\"/>" },
    { type: "sldNum", name: "Slide Number Placeholder", locks: "<a:spLocks noGrp=\"1\"/>", fallback: null }
] as const

/**  the shape of a placeholder type in a notes part or the notes master  */
const notesPlaceholder = (doc: Document, type: string): Element | null =>
    elements(doc, "p:sp").find((sp) => firstElement(sp, "p:ph")?.getAttribute("type") === type) ?? null

/**  a `p:ph` element as XML text, with the attributes of the given one  */
const phXml = (ph: Element): string => {
    let attrs = ""
    for (let i = 0; i < ph.attributes.length; i++) {
        const attr = ph.attributes.item(i)
        if (attr !== null && !attr.name.startsWith("xmlns"))
            attrs += ` ${attr.name}="${xmlEscape(attr.value, true)}"`
    }
    return `<p:ph${attrs}/>`
}

/**  the placeholder shapes of a new notes slide, as PowerPoint creates
     them: each placeholder the notes master has (by type, with its idx --
     an idx of another master placeholder would inherit that one's frame),
     with an empty notes body and the master's slide-number field  */
const notesShapes = (master: Document | null, lang: string): string => {
    let id = 2
    let xml = ""
    for (const spec of NOTES_PLACEHOLDERS) {
        const sp = master === null ? null : notesPlaceholder(master, spec.type)
        const ph = sp === null ? null : firstElement(sp, "p:ph")
        const field = spec.type === "sldNum" && sp !== null ? firstElement(sp, "a:fld") : null
        if ((ph === null && spec.fallback === null) || (spec.type === "sldNum" && field === null))
            continue
        let body = ""
        if (spec.type === "body")
            body = "<p:txBody><a:bodyPr/><a:lstStyle/></p:txBody>"
        else if (field !== null)
            body = "<p:txBody><a:bodyPr/><a:lstStyle/><a:p>"
                + `<a:fld id="${xmlEscape(field.getAttribute("id") ?? "", true)}" type="slidenum">`
                + `<a:rPr lang="${xmlEscape(lang, true)}"/><a:t>\u2039#\u203A</a:t></a:fld></a:p></p:txBody>`
        xml += `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${spec.name} ${id - 1}"/><p:cNvSpPr>${spec.locks}</p:cNvSpPr>`
            + `<p:nvPr>${ph === null ? spec.fallback ?? "" : phXml(ph)}</p:nvPr></p:nvSpPr><p:spPr/>${body}</p:sp>`
        id++
    }
    return xml
}

/**  the notes body of a notes part, created from the notes master when
     the part has none  */
const notesBodyText = (notes: Document, master: Document | null, lang: string): Element => {
    let sp = notesPlaceholder(notes, "body")
    if (sp === null) {
        const spec = parseXml(`<p:spTree xmlns:a="${NS_A}" xmlns:p="${NS_P}">${notesShapes(master, lang)}</p:spTree>`)
        const spTree = firstElement(notes, "p:spTree")
        const body = notesPlaceholder(spec, "body") as Element
        const ids = PartAllocator.shapeIds(notes)
        firstElement(body, "p:cNvPr")?.setAttribute("id", String(ids()))
        sp = notes.importNode(body, true) as Element
        spTree?.insertBefore(sp, elements(spTree, "p:extLst").find((el) => el.parentNode === spTree) ?? null)
    }
    let txBody = firstElement(sp, "p:txBody")
    if (txBody === null) {
        txBody = notes.createElementNS(NS_P, "p:txBody")
        txBody.appendChild(notes.createElementNS(NS_A, "a:bodyPr"))
        txBody.appendChild(notes.createElementNS(NS_A, "a:lstStyle"))
        sp.appendChild(txBody)
    }
    return txBody
}

/**  write the text of a notes part's notes body: a bullet is always one
     of the paragraph's own (state reads it back as written), its hanging
     indent the inherited list style's where it has one  */
const writeNotesBody = (notes: Document, master: Document | null, text: RichText, lang: string): void => {
    const txBody = notesBodyText(notes, master, lang)
    const style = notesListStyle(txBody.parentNode as Element, master)
    setBodyText(txBody, text, false, lang, false, (lvl) => ({ bullet: false, hanging: style(lvl).hanging }))
}

/**
 *  Write the speaker notes of a slide. An existing notes part keeps
 *  everything but the text of its notes body (the slide's own copy when
 *  it shares one); a new one is built from the notes master's
 *  placeholders, as PowerPoint creates it, and related to the slide and
 *  the notes master.
 *
 *  @param pkg - the deck package
 *  @param slidePart - the slide part
 *  @param slideRels - the slide's relationships (edited in place)
 *  @param text - the notes text: plain or paragraphs and runs (a bullet
 *                where the notes master's list style shows none: a bullet
 *                character)
 *  @param notesMaster - the deck's notes master part
 *  @param lang - the language of the notes text
 *  @param shared - whether the slide's notes part belongs to another
 *                  slide or none
 */
const setNotes = async (pkg: Package, slidePart: string, slideRels: Document, text: RichText, notesMaster: string,
    lang: string, shared: boolean): Promise<void> => {
    const master = notesMaster !== "" && pkg.has(notesMaster) ? await pkg.xml(notesMaster) : null
    const current = pkg.targets(slidePart, slideRels).find((t) => t.kind === "notesSlide")?.target ?? null
    if (current !== null && pkg.has(current)) {
        const own = shared ? await unshareNotes(pkg, slidePart, slideRels) ?? current : current
        const notes = await pkg.xml(own)
        writeNotesBody(notes, master, text, lang)
        pkg.write(own, notes)
        return
    }
    const notesPart = pkg.alloc.part("ppt/notesSlides", "notesSlide", ".xml")
    const notes = parseXml("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        + `<p:notes xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">`
        + "<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"
        + `<p:grpSpPr/>${notesShapes(master, lang)}</p:spTree></p:cSld>`
        + "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>")
    writeNotesBody(notes, master, text, lang)
    pkg.write(notesPart, notes)
    pkg.write(relsPartOf(notesPart),
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        + `<Relationship Id="rId1" Type="${REL}/notesMaster" Target="${xmlEscape(relTarget(notesPart, notesMaster), true)}"/>`
        + `<Relationship Id="rId2" Type="${REL}/slide" Target="../slides/${path.posix.basename(slidePart)}"/>`
        + "</Relationships>")
    await pkg.typeAs(notesPart, "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml")
    for (const rel of pkg.targets(slidePart, slideRels))
        if (rel.kind === "notesSlide")
            rel.el.parentNode?.removeChild(rel.el)
    pkg.addRel(slideRels, `${REL}/notesSlide`, `../notesSlides/${path.posix.basename(notesPart)}`)
}

/**  give a slide its own copy of its notes part (one that may belong to
     another slide, or to none), with the back-reference pointing at this
     slide; returns the copy, null when the slide has no notes  */
const unshareNotes = async (pkg: Package, slidePart: string, slideRels: Document): Promise<string | null> => {
    const rel = pkg.targets(slidePart, slideRels).find((t) => t.kind === "notesSlide")
    const notesPart = rel?.target ?? null
    if (rel === undefined || notesPart === null || !pkg.has(notesPart))
        return null
    const owner = notesOwner({ part: notesPart, doc: await pkg.xml(notesPart), rels: pkg.targets(notesPart, await pkg.rels(notesPart)) })
    const copy = await pkg.clonePart(pkg, notesPart, new Map([ [ owner ?? slidePart, slidePart ] ]))
    if (owner === null) {
        const copyRels = await pkg.rels(copy)
        pkg.addRel(copyRels, `${REL}/slide`, relTarget(copy, slidePart))
        pkg.writeRels(copy, copyRels)
    }
    rel.el.setAttribute("Target", relTarget(slidePart, copy))
    return copy
}

/**  replace the `pptc-hlink` markers of the text writer, the el.add
     finishing and el.set by relationships: an external hyperlink for a
     URL, a slide relationship and a slide jump for a slide link  */
const wireHyperlinks = (pkg: Package, part: string, slide: Document, slideRels: Document, links: Map<string, string>): void => {
    for (const hlink of elements(slide, "a:hlinkClick")) {
        const target = hlink.getAttribute(HLINK_ATTR)
        if (target === null)
            continue
        hlink.removeAttribute(HLINK_ATTR)
        let rid: string
        if (target.startsWith("slide:")) {
            const to = links.get(target)
            if (to === undefined)
                throw new PptcError("E_ENGINE", `slide link '${target}' has no resolved target`)
            rid = pkg.addRel(slideRels, `${REL}/slide`, relTarget(part, to))
            hlink.setAttribute("action", "ppaction://hlinksldjump")
        }
        else
            rid = pkg.addRel(slideRels, `${REL}/hyperlink`, target, true)
        hlink.setAttributeNS(NS_R, "r:id", rid)
    }
}

/**  drop links to removed slides (hyperlink jumps, zoom) with their
     relationship; returns whether anything was dropped  */
export const dropLinksToRemoved = (pkg: Package, owner: string, doc: Document | null, rels: Document, removed: Set<string>): boolean => {
    let changed = false
    for (const { el: rel, id, kind, target } of pkg.targets(owner, rels)) {
        if (kind !== "slide" || target === null || !removed.has(target))
            continue
        rel.parentNode?.removeChild(rel)
        changed = true
        if (doc !== null)
            for (const tag of [ "a:hlinkClick", "a:hlinkHover", "p:sld" ])
                for (const el of elements(doc, tag))
                    if (el.getAttribute("r:id") === id)
                        el.parentNode?.removeChild(el)
    }
    return changed
}

/**
 *  Create a new, empty slide from a layout of the deck.
 *
 *  @param pkg - the deck package
 *  @param layoutPart - the layout part to base the slide on
 *  @returns the new slide part
 */
export const createSlide = async (pkg: Package, layoutPart: string): Promise<string> => {
    const part = pkg.alloc.part("ppt/slides", "slide", ".xml")
    const slide = parseXml(slideFromLayout(await pkg.text(layoutPart)))
    const rels = parseXml(EMPTY_RELS)
    pkg.addRel(rels, `${REL}/slideLayout`, relTarget(part, layoutPart))

    /*  cloned placeholders may reference layout relationships (a picture
        fill, a hyperlink): the slide gets its own relationship to the same
        target, as the layout's ids mean nothing on the slide  */
    if (slide.documentElement !== null)
        await adoptLayoutRels(pkg, part, rels, layoutPart, slide.documentElement)
    pkg.write(part, slide)
    pkg.writeRels(part, rels)
    await pkg.typeAs(part, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")
    return part
}

/**  what one touched output slide needs beyond its plan entry  */
export interface SlideWork {
    /**  the output slide part  */
    part: string
    /**  the plan entry  */
    entry: SlidePlanEntry
    /**  input slide parts removed by this apply  */
    removed: Set<string>
    /**  whether the slide's notes part belongs to another slide or none  */
    sharedNotes: boolean
    /**  the deck's notes master part  */
    notesMaster: string
    /**  generated elements of this apply, null when there are none  */
    generated: Generated | null
    /**  the language of text that states none (the deck language)  */
    lang: string
    /**  output slide part of every slide link of the plan  */
    links: Map<string, string>
    /**  the deck's layout parts by layout index (a layout change)  */
    layouts: string[]
    /**  the slide's theme slots as RRGGBB when an el.set gives a table
         cell a fill (its text color by contrast), else empty  */
    palette: Partial<Record<SchemeColor, string>>
}

/**  what one slide pass did beyond its repairs: the images el.set
     replaced, the images layout content brought in, the replacements of
     each text.replace in the slide's existing content, whether a
     text.replace removed a run that showed an image (a picture-filled run),
     how many replacements it made in the slide's existing notes, and the
     charts whose data el.set rewrote  */
export interface SlideEdited extends Repair {
    /**  the elements whose moves along connectors end over text (the
         element's address, the texts it covers): W_ANIM_STATIC  */
    endsOverText: { element: string, covers: string[] }[]
    swaps: ImageSwap[]
    pictures: PictureShown[]
    charts: ChartDataDone[]
    diagrams: string[]
    adopted: ImageSwap[]
    replaced: { op: number, count: number }[]
    runImages: boolean
    notesReplaced: number
}

/**  what one slide pass carries from step to step  */
interface Pass {
    /**  the deck package, the slide and its work  */
    pkg: Package
    work: SlideWork
    part: string
    slide: Document
    rels: Document
    /**  relationship ids that content a step changed or removed referenced
         (they go when nothing references them any more)  */
    unused: Set<string>
    /**  relationship ids that go although referenced (a removed SmartArt's
         drawing, referenced from its data part)  */
    forced: Set<string>
    /**  shape ids that left the slide (their animations go)  */
    gone: Set<string>
    /**  image relationship ids of the slide before its edits  */
    images: Set<string>
    /**  images el.set replaced, charts whose data it rewrote  */
    swaps: ImageSwap[]
    charts: ChartDataDone[]
    /**  relationship ids of the SmartArt parts (data, drawing) whose text
         a text.replace changed  */
    diagrams: string[]
    /**  the image each picture an el.set gave a new one shows last, by
         content hash  */
    shown: Map<Element, string>
    /**  images the layout changes brought in, relationship ids of the
         placeholders they removed; null without a layout change  */
    relaid: { images: string[], refs: Set<string> } | null
    /**  images footer-band placeholders brought in and gave up  */
    bands: { images: string[], removed: string[] }[]
    /**  the layout's copies of footer-band placeholders the band steps put
         in (what a step tagged with the band type addresses)  */
    copies: Map<BandType, Element>
    /**  replacements of each text.replace in the slide's content, whether
         one removed a picture-filled run, those to make in its notes  */
    replaced: { op: number, count: number }[]
    runImages: boolean
    notesReplaces: PlannedReplace[]
    /**  whether a step wrote the notes  */
    notesSet: boolean
    /**  the shape each generated element became, null before the first
         `add` step brought them in  */
    placed: Map<PlannedElement, Element> | null
    /**  the slide's layout and master (list styles, footer band), read
         when a step first needs them -- after the layout changes  */
    context: { layoutPart: string | null, layoutDoc: Document | null, masterDoc: Document | null } | null
    /**  the elements an el.set renamed, by their key (later steps
         address them by it)  */
    renamed: Map<string, Element>
    /**  the timing elements an animation step wrote with a shape's id:
         they follow the shape when a repair renumbers it  */
    animRefs: { node: Element, shape: Element }[]
    /**  relationship ids the effects an animation step removed referenced
         (a sound): they go unless still referenced  */
    cleared: string[]
    /**  the slide's effects before its steps (what a removal by position
         counts from)  */
    effects: EffectAt[]
    /**  where the moves of anim.explain left the elements so far, per
         sequence (the main one, a trigger element's) -- a move continues
         its sequence's; the end picture of each  */
    seqOffsets: Map<Element | "main", Offsets>
    /**  the elements a move took along a connector, with the move's
         address of them and the sequences it moved them in  */
    along: Map<Element, { label: string, seqs: Set<Element | "main"> }>
}

/**  the error of an addressed shape the slide lacks  */
const missing = (pass: Pass, what: string): PptcError =>
    new PptcError("E_ADDR_NOTFOUND", `slide ${pass.part}: no ${what}`)

/**  the slide's layout and master, read once (after the layout changes)  */
const contextOf = async (pass: Pass): Promise<NonNullable<Pass["context"]>> => {
    if (pass.context === null) {
        const { pkg, part, rels } = pass
        const layoutPart = pkg.targets(part, rels).find((t) => t.kind === "slideLayout")?.target ?? null
        const layoutDoc = layoutPart !== null && pkg.has(layoutPart) ? await pkg.xml(layoutPart) : null
        const masterPart = layoutPart === null || layoutDoc === null ? null
            : pkg.targets(layoutPart, await pkg.rels(layoutPart)).find((t) => t.kind === "slideMaster")?.target ?? null
        const masterDoc = masterPart !== null && pkg.has(masterPart) ? await pkg.xml(masterPart) : null
        pass.context = { layoutPart, layoutDoc, masterDoc }
    }
    return pass.context
}

/**  the list style a placeholder inherits (bullets by level)  */
const listStyleOf = async (pass: Pass, shape: Element): Promise<ListStyle> => {
    const { layoutDoc, masterDoc } = await contextOf(pass)
    return placeholderListStyle(shape, layoutDoc, masterDoc)
}

/**  the name of a shape  */
const nameOf = (shape: Element): string => firstElement(shape, "p:cNvPr")?.getAttribute("name") ?? ""

/**  an element by its key: a top-level shape by name, a group's child
     by its path, an element an earlier step renamed, grouped or
     ungrouped by its key -- a
     footer-band placeholder of a step tagged with its type is what the
     band step left (the layout's copy, else the slide's own by name)  */
const shapeNamed = (pass: Pass, name: string, band?: BandType): Element | null => {
    const copy = band === undefined ? undefined : pass.copies.get(band)
    if (copy !== undefined)
        return copy
    const path = keyPath(name)
    /*  the deepest part of the path a step put elsewhere (a rename, a
        group, an ungroup) starts the walk  */
    let start = 0
    for (let i = path.length - 1; i > 0; i--)
        if (pass.renamed.has(elementKey(path.slice(0, i + 1)))) {
            start = i
            break
        }
    let shape: Element | null = null
    for (let i = start; i < path.length; i++) {
        const renamed = pass.renamed.get(elementKey(path.slice(0, i + 1)))
        if (renamed !== undefined)
            shape = renamed.parentNode === null ? null : renamed
        else if (i === 0)
            shape = findShape(pass.slide, path[0] as string, isTopLevel)
        else
            shape = shape === null || shape.nodeName !== "p:grpSp" ? null
                : shapeChildren(shape).find((child) => nameOf(child) === path[i]) ?? null
        if (shape === null)
            return null
    }
    return shape
}

/**  shapes left the slide: their glued connectors keep their place,
     their animations go at the end of the pass  */
const leave = (pass: Pass, ids: string[]): void => {
    ids.forEach((id) => pass.gone.add(id))
    dropGlue(pass.slide, ids)
}

/**  the relationship ids a shape references are candidates to go  */
const release = (pass: Pass, shape: Element): void => {
    for (const ref of relRefs(shape))
        pass.unused.add(ref.attr.value)
}

/**  how the replay applies one step kind  */
type StepHandler<K extends SlideStep["kind"]> = (pass: Pass, step: StepOf<K>) => Promise<void>

/**
 *  The replay table: one handler per step kind. A new step kind gets its
 *  handler here; the replay loop stays as it is.
 */
const REPLAY: { [K in SlideStep["kind"]]: StepHandler<K> } = {
    /*  a layout change: every later step addresses the new layout's
        placeholders; those it removed take their animations and
        references along, those it cloned get relationships of their own  */
    relayout: async (pass, step) => {
        const { pkg, part, slide, rels } = pass
        const done = await applyRelayout(pkg, part, slide, rels, [ step.relayout ], pass.work.layouts)
        /*  what the slide inherits comes from the new layout now  */
        pass.context = null
        pass.relaid ??= { images: [], refs: new Set() }
        for (const shape of done.removed) {
            release(pass, shape)
            for (const ref of relRefs(shape))
                pass.relaid.refs.add(ref.attr.value)
        }
        leave(pass, goneIds(slide, done.removed))
        for (const { shape, layout } of done.created)
            pass.relaid.images.push(...await adoptLayoutRels(pkg, part, rels, layout, shape))
    },

    /*  text.replace on the content the slide carried before the apply
        (earlier ops' changes are left out); its notes at the end  */
    replace: async (pass, { replace }) => {
        const done = replaceExisting(pass.slide, replace)
        /*  the SmartArt it reaches: node texts and drawing alike  */
        let count = done.count
        for (const frame of done.diagrams) {
            const smart = await replaceInSmartArt(pass.pkg, pass.part, pass.rels, frame, replace)
            count += smart.count
            pass.diagrams.push(...smart.parts.filter((id) => !pass.diagrams.includes(id)))
        }
        pass.replaced.push({ op: replace.op, count })
        for (const id of done.refs) {
            pass.unused.add(id)
            pass.runImages ||= pass.images.has(id)
        }
        if (replace.notes)
            pass.notesReplaces.push(replace)
    },

    /*  a removal: the shape's references may go, a removed SmartArt's
        drawing goes, its animations go at the end  */
    remove: async (pass, step) => {
        const { pkg, slide } = pass
        const shape = shapeNamed(pass, step.name, step.band)
        if (shape === null)
            return
        release(pass, shape)
        const targetOf = new Map(pkg.targets(pass.part, pass.rels).map((t) => [ t.id, t.target ]))
        for (const relIds of elements(shape, "dgm:relIds")) {
            const data = targetOf.get(relIds.getAttribute("r:dm") ?? "") ?? null
            const relId = data !== null && pkg.has(data)
                ? firstElement(await pkg.xml(data), "dsp:dataModelExt")?.getAttribute("relId") ?? undefined : undefined
            if (relId !== undefined)
                pass.forced.add(relId)
        }
        const group = shape.parentNode as Element | null
        removeShape(shape)
        if (step.band !== undefined && pass.copies.get(step.band) === shape)
            pass.copies.delete(step.band)
        leave(pass, goneIds(slide, [ shape ]))
        /*  a group's child: the group takes its children's bounds  */
        if (group?.nodeName === "p:grpSp")
            refitGroups(group)
    },

    /*  a placeholder's text (its references may go unless appended to),
        or a picture into a picture placeholder  */
    fill: async (pass, { fill }) => {
        const { pkg, slide, rels } = pass
        if (fill.text !== undefined) {
            const shape = findShape(slide, fill.phName, isPlaceholder(fill.phIdx))
            if (shape === null)
                throw missing(pass, `placeholder '${fill.phName}'`)
            if (!fill.append)
                release(pass, shape)
            setShapeText(shape, fill.text, fill.append, pass.work.lang, false, await listStyleOf(pass, shape))
            return
        }
        if (fill.image === undefined)
            return
        const ext = path.extname(fill.image).slice(1).toLowerCase() || "png"
        const media = pkg.alloc.part("ppt/media", "image", `.${ext}`)
        const bytes = readFileSync(fill.image)
        pkg.write(media, bytes)
        await pkg.typePart(media, "", media)
        const rid = pkg.addRel(rels, `${REL}/image`, `../media/${path.posix.basename(media)}`)
        if (!fillPicturePlaceholder(slide, rid, fill.phIdx, fill.frame, imageSize(bytes), fill.fit ?? "crop", fill.focus ?? null))
            throw missing(pass, `empty picture placeholder idx ${fill.phIdx}`)
    },

    /*  an el.set: what the element referenced before may become unused;
        every image swap counts (the content guard checks them as a
        multiset, an image swapped again included)  */
    edit: async (pass, { edit }) => {
        const shape = shapeNamed(pass, edit.name, edit.band)
        if (shape === null)
            throw missing(pass, `element '${edit.name}'`)
        release(pass, shape)
        /*  a group's child takes its frame on the slide: in its group's
            child space, the group fitted to its children again  */
        const group = (shape.parentNode as Element | null)?.nodeName === "p:grpSp" ? shape.parentNode as Element : null
        const frame = edit.set.frame
        const applied = group === null || frame === undefined ? edit : { ...edit, set: { ...edit.set, frame: childFramePatch(shape, frame) } }
        const swap = await applyEdit(pass.pkg, pass.part, pass.rels, shape, applied, pass.work.lang, await listStyleOf(pass, shape),
            pass.work.palette)
        if (group !== null && frame !== undefined)
            refitGroups(group)
        if (edit.set.rename !== undefined)
            pass.renamed.set(edit.name, shape)
        if (swap !== null) {
            pass.swaps.push(swap)
            if (swap.to !== null)
                pass.shown.set(shape, swap.to)
        }
        if (edit.set.data !== undefined)
            pass.charts.push(await setChartData(pass.pkg, pass.part, pass.rels, shape, edit.set.data))
    },

    /*  the slide's own background: a picture in a media part of its own
        (cropped to the slide's aspect at its focus), the old one's
        picture may go  */
    background: async (pass, { background }) => {
        const { pkg, slide, rels } = pass
        for (const id of backgroundRefs(slide))
            pass.unused.add(id)
        if (background.kind !== "image") {
            writeBackground(slide, background)
            return
        }
        const ext = path.extname(background.image).slice(1).toLowerCase() || "png"
        const media = pkg.alloc.part("ppt/media", "image", `.${ext}`)
        const bytes = readFileSync(background.image)
        pkg.write(media, bytes)
        await pkg.typePart(media, "", media)
        const rid = pkg.addRel(rels, `${REL}/image`, `../media/${path.posix.basename(media)}`)
        const size = await slideSizeOf(pkg)
        const crop = background.fit === "crop" ? fitImage({ x: 0, y: 0, w: size.w, h: size.h }, imageSize(bytes), "crop", background.focus)
            : null
        writeBackground(slide, background, rid, crop)
    },

    /*  a footer-band placeholder set anew: the slide's own goes (its
        references and animations along), the layout's copy comes  */
    band: async (pass, step) => {
        const { layoutPart } = await contextOf(pass)
        const band = await setBandPlaceholder(pass.pkg, pass.part, pass.slide, pass.rels, layoutPart, step.band, step.content,
            pass.work.lang, pass.copies)
        pass.bands.push(band)
        for (const id of band.refs)
            pass.unused.add(id)
        leave(pass, band.gone)
        if (band.clone !== null)
            pass.copies.set(step.band, band.clone)
        else if (step.content === false)
            pass.copies.delete(step.band)

        /*  a date's format or fixed text: on the layout's copy, else on
            the slide's own date placeholder  */
        if (step.date !== undefined)
            for (const sp of band.clone !== null ? [ band.clone ] : bandShapes(pass.slide, step.band))
                setDateField(sp, step.date, pass.work.lang)
    },

    notes: async (pass, step) => {
        const { work } = pass
        await setNotes(pass.pkg, pass.part, pass.rels, step.text, work.notesMaster, work.lang, work.sharedNotes)
        pass.notesSet = true
    },

    /*  a generated element enters the shape tree in front when its el.add
        comes (the first one brings all of the slide's in), then moves
        where its zOrder says -- a move counts only the shapes there at
        that point  */
    add: async (pass, step) => {
        if (pass.placed === null)
            pass.placed = pass.work.generated === null ? new Map()
                : await pass.work.generated.transplant(pass.pkg, pass.work.entry, pass.slide, pass.rels, pass.part, pass.gone)
        let shape = pass.placed.get(step.element)
        if (shape === undefined)
            return
        enter(pass.slide, shape)
        if (step.element.rename !== undefined)
            firstElement(shape, "p:cNvPr")?.setAttribute("name", step.element.rename)
        /*  a glued or elbow/curved connector: a real connector, routed  */
        const spec = step.element.spec
        if (spec.type === "connector" && (step.element.glue !== undefined || (spec.route ?? "straight") !== "straight")) {
            shape = makeConnector(shape)
            pass.placed.set(step.element, shape)
            const ends: { from?: GlueEnd, to?: GlueEnd } = {}
            for (const key of [ "from", "to" ] as const) {
                const glue = step.element.glue?.[key]
                const end = glue === undefined ? null : typeof glue.target === "string" ? shapeNamed(pass, glue.target)
                    : pass.placed.get(glue.target) ?? null
                if (glue !== undefined && end === null)
                    throw missing(pass, `element the connector '${step.element.name ?? ""}' is glued to`)
                if (glue !== undefined && end !== null)
                    ends[key] = { shape: end, side: glue.side }
            }
            if (spec.route !== undefined && spec.route !== "straight")
                setPreset(shape, spec.route === "elbow" ? "bentConnector3" : "curvedConnector3")
            else
                setPreset(shape, "straightConnector1")
            glueConnector(pass.slide, shape, ends, await inheritedOf(pass))
        }
        moveShape(shape, "front")
        moveShape(shape, step.zOrder)
    },

    zOrder: async (pass, step) => {
        const shape = typeof step.target === "string" ? shapeNamed(pass, step.target, step.band)
            : pass.placed?.get(step.target) ?? null
        if (shape !== null)
            moveShape(shape, step.zOrder)
    },

    /*  a glued connector routed anew between its ends as they lie now  */
    route: async (pass, step) => {
        const shape = typeof step.target === "string" ? shapeNamed(pass, step.target) : pass.placed?.get(step.target) ?? null
        if (shape !== null && shape.parentNode !== null && shape.nodeName === "p:cxnSp")
            routeGlued(pass.slide, shape, await inheritedOf(pass))
    },

    /*  elements grouped: existing ones (by key) and generated ones;
        later steps find them, and the group, by their keys  */
    group: async (pass, { group }) => {
        const members = group.members.map((m) => typeof m === "string" ? shapeNamed(pass, m) : pass.placed?.get(m) ?? null)
        if (members.some((m) => m === null || m.parentNode === null))
            throw missing(pass, `element of group '${group.name}'`)
        const el = groupShapes(pass.slide, members as Element[], group.name, pass.gone)
        pass.renamed.set(group.key, el)
        group.members.forEach((m, i) => {
            if (typeof m === "string")
                pass.renamed.set(m, members[i] as Element)
        })
    },

    /*  a group ungrouped: its children take its place, found by their
        keys later; the group's id leaves the slide  */
    ungroup: async (pass, step) => {
        const group = shapeNamed(pass, step.target)
        if (group === null || group.nodeName !== "p:grpSp")
            throw missing(pass, `group '${step.name}'`)
        const children = step.children.map((key) => [ key, shapeNamed(pass, key) ] as const)
        const id = idOfShape(group)
        ungroupShape(group)
        for (const [ key, child ] of children)
            if (child !== null)
                pass.renamed.set(key, child)
        leave(pass, [ id ])
    },

    /*  an animation change: effects removed (their sounds may go) or
        appended to a sequence, each with its target's shape id as it is
        now -- the elements naming an id follow a shape renumbered later  */
    anim: async (pass, { anim }) => {
        const shapeOf = (el: AnimElement, what: string): Element => {
            const shape = typeof el === "string" ? shapeNamed(pass, el) : pass.placed?.get(el) ?? null
            if (shape === null || shape.parentNode === null)
                throw missing(pass, what)
            return shape
        }
        const seqOf = (seq: PlannedAnimSeq): SequenceRef => seq.kind === "main" ? seq
            : { kind: "trigger", spid: idOfShape(shapeOf(seq.el, `trigger element '${seq.label}'`)) }
        if (anim.action === "clear") {
            const spid = anim.target === null ? null : idOfShape(shapeOf(anim.target, "element to clear the animations of"))
            pass.cleared.push(...anim.nth !== undefined && anim.seq !== null && spid !== null
                ? clearNth(pass.slide, pass.effects, seqOf(anim.seq), spid, anim.nth)
                : clearAnimations(pass.slide, anim.seq === null ? null : seqOf(anim.seq), spid))
            return
        }
        const seq = seqOf(anim.seq)
        const trigger = anim.seq.kind === "trigger" ? shapeOf(anim.seq.el, "trigger element") : null
        for (const step of anim.steps) {
            const shape = shapeOf(step.target, `element '${step.label}' to animate`)
            const spid = idOfShape(shape)
            /*  a move of anim.explain: its path from the slide as it lies  */
            const motion = step.motion
            const offsets = pass.seqOffsets.get(trigger ?? "main") ?? new Map<Element, Point>()
            pass.seqOffsets.set(trigger ?? "main", offsets)
            const connector = motion === undefined || motion.kind === "by" || motion.kind === "to" ? null
                : shapeOf(motion.connector, `connector '${motion.label}'`)
            const arrival = motion?.kind === "ripple" && motion.target !== null ? shapeOf(motion.target, "element a packet arrives at") : null
            const path = motion === undefined ? step.path : motionPath(motion, shape, connector, arrival, await slideSizeOf(pass.pkg),
                offsets, step.label)
            if (motion?.kind === "along") {
                const along = pass.along.get(shape) ?? { label: step.label, seqs: new Set<Element | "main">() }
                pass.along.set(shape, along)
                along.seqs.add(trigger ?? "main")
            }
            /*  one step at a time: each written id belongs to its step's
                shape, or to the trigger (a new sequence's condition)  */
            for (const node of appendEffects(pass.slide, seq, effectSpecs(pass, { ...step, path }, shape, spid)
                .map((spec) => ({ spec, group: 1 }))))
                pass.animRefs.push({ node, shape: trigger !== null && node.parentNode?.parentNode?.nodeName === "p:cond" ? trigger : shape })
        }
    }
}

/**  the least area (square inches) an element must cover of a text to
     hide it, as the overlap lint counts  */
const COVERED_AREA = 0.05 * 914400 * 914400

/**  the alignments of a paragraph (`algn`) the text box estimate knows  */
const ALIGNS: Readonly<Record<string, TextLayout["align"]>> = { l: "left", ctr: "center", r: "right" }

/**  how the text of a shape lies in its frame (EMU) as its XML says: its
     paragraphs, its largest font size (18 pt when it inherits one), the
     body's anchoring and inner margins, the paragraphs' alignment; null
     when the estimate would not hold -- a placeholder (its text formats
     inherited), vertical text, text columns: its whole frame counts  */
const textLayoutOf = (shape: Element): TextLayout | null => {
    const body = childrenOf(shape, [ "p:txBody" ])[0]
    const pr = body === undefined ? undefined : childrenOf(body, [ "a:bodyPr" ])[0]
    if (body === undefined || pr === undefined || firstElement(shape, "p:ph") !== null
        || ![ "", "horz" ].includes(pr.getAttribute("vert") ?? "") || Number(pr.getAttribute("numCol") ?? "1") > 1)
        return null
    const paras = childrenOf(body, [ "a:p" ])
    const sizes = [ ...elements(body, "a:rPr"), ...elements(body, "a:endParaRPr") ].map((r) => Number(r.getAttribute("sz") ?? "NaN") / 100)
        .filter((sz) => Number.isFinite(sz) && sz > 0)
    const aligns = new Set(paras.map((para) => childrenOf(para, [ "a:pPr" ])[0]?.getAttribute("algn") ?? "l"))
    const anchor = pr.getAttribute("anchor")
    const inset = (name: string, def: number): number => {
        const v = Number(pr.getAttribute(name) ?? "NaN")
        return Number.isFinite(v) ? v : def
    }
    return {
        lines: paras.map(paragraphText),
        sizePt: sizes.length === 0 ? 18 : Math.max(...sizes),
        anchor: anchor === "ctr" ? "middle" : anchor === "b" ? "bottom" : "top",
        align: aligns.size === 1 ? ALIGNS[[ ...aligns ][0] as string] ?? null : null,
        inset: [ inset("lIns", 91440), inset("tIns", 45720), inset("rIns", 91440), inset("bIns", 45720) ]
    }
}

/**  the texts an element covers where its moves end (its offset from its
     place, EMU): the shapes with text below it in the stacking order (its
     top-level element's), by the box their text takes in their frame on
     the slide (estimated: `textBox`; a placeholder's whole frame) --
     prompt boxes and empty placeholders aside  */
const coveredAtEnd = (shape: Element, offset: { x: number, y: number }, inherited: Inherited): string[] => {
    const box = slideBoxOf(shape)
    if (box === null)
        return []
    const end = { x: box.x + offset.x, y: box.y + offset.y, w: box.w, h: box.h }
    let top = shape
    while (top.parentNode !== null && (top.parentNode as Element).nodeName === "p:grpSp")
        top = top.parentNode as Element
    const tree = top.parentNode as Element | null
    if (tree === null)
        return []
    const below = shapeChildren(tree)
    const covered: string[] = []
    const visit = (el: Element): void => {
        if (el.nodeName === "p:grpSp") {
            shapeChildren(el).forEach(visit)
            return
        }
        const name = firstElement(el, "p:cNvPr")?.getAttribute("name") ?? ""
        const text = elements(el, "a:t").map((t) => t.textContent ?? "").join("").trim()
        if (el.nodeName !== "p:sp" || text === "" || name.startsWith(PROMPT_BOX_PREFIX))
            return
        const xf = xfrmOf(el) ?? inherited(el)
        if (xf === null)
            return
        const frame = slideFrame(chainOf(el), xf)
        const layout = textLayoutOf(el)
        const b = layout === null ? frame : textBox(frame, layout, 12700)
        if (b === null)
            return
        const w = Math.min(end.x + end.w, b.x + b.w) - Math.max(end.x, b.x)
        const h = Math.min(end.y + end.h, b.y + b.h) - Math.max(end.y, b.y)
        if (w > 0 && h > 0 && w * h > COVERED_AREA)
            covered.push(name)
    }
    below.slice(0, below.indexOf(top)).forEach(visit)
    return covered
}

/**  the colour of a shape's own solid fill as the slide writes it (a
     theme colour with its modifiers), null without one  */
const ownFillColor = (shape: Element): Element | null =>
    childrenOf(childrenOf(childrenOf(shape, [ "p:spPr" ])[0] ?? null, [ "a:solidFill" ])[0] ?? null)[0] ?? null

/**  the slide size of a deck (EMU)  */
const slideSizeOf = async (pkg: Package): Promise<{ w: number, h: number }> => {
    const size = firstElement(await pkg.xml("ppt/presentation.xml"), "p:sldSz")
    return { w: Number(size?.getAttribute("cx") ?? "12192000"), h: Number(size?.getAttribute("cy") ?? "6858000") }
}

/**  the shape id of a shape  */
const idOfShape = (shape: Element): string => firstElement(shape, "p:cNvPr")?.getAttribute("id") ?? ""

/**  whether a shape still lies on the slide (neither it nor a group
     holding it was removed)  */
const onSlide = (slide: Document, shape: Element): boolean => {
    let node: Element | Document | null = shape
    while (node !== null && node !== slide)
        node = node.parentNode as Element | Document | null
    return node === slide
}

/**  the effects of one planned animation step on its shape: one, or one
     per paragraph -- `each`: per paragraph with text, the first at the
     step's start, the others on click; a range: per paragraph of it, the
     first at the step's start, the others with it (PowerPoint's build by
     paragraph takes one paragraph per effect: an effect over a range it
     turns into one per paragraph of the whole text when it opens it)  */
const effectSpecs = (pass: Pass, step: PlannedAnimStep, shape: Element, spid: string): EffectSpec[] => {
    const ref = findEffect(step.type, step.effect, step.dir === "" ? undefined : step.dir)
    if (typeof ref === "string")
        throw new PptcError("E_ENGINE", ref)
    const base: EffectSpec = {
        ref, target: { spid, part: null }, start: step.start, delay: Math.round(step.delay * 1000),
        duration: step.duration === null ? null : Math.round(step.duration * 1000),
        repeat: step.repeat === null ? null : step.repeat === "indefinite" ? "indefinite" : String(Math.round(step.repeat * 1000)),
        autoRev: step.autoReverse, rewind: step.rewind, color: step.color, amount: step.amount, path: step.path, grpId: null, build: null,
        ...step.ease !== undefined && { ease: step.ease }
    }
    /*  a highlight's way back: the element's own fill as the slide gives it  */
    const own = step.ownFill === true ? ownFillColor(shape) : null
    if (own !== null)
        base.colorEl = own
    const part = step.part
    if (part === null)
        return [ base ]
    if ("series" in part)
        return [ { ...base, target: { spid, part: { kind: "chart", series: part.series, category: -4, step: "series" } } } ]
    if ("category" in part)
        return [ { ...base, target: { spid, part: { kind: "chart", series: -4, category: part.category, step: "category" } } } ]
    if (part.paragraph !== "each") {
        const [ st, end ] = typeof part.paragraph === "number" ? [ part.paragraph, part.paragraph ] : part.paragraph
        return Array.from({ length: end - st + 1 }, (_, n) => ({ ...base, start: n === 0 ? step.start : "with",
            target: { spid, part: { kind: "para", st: st + n, end: st + n } } }))
    }
    const paras = childrenOf(firstElement(shape, "p:txBody"), [ "a:p" ]).flatMap((para, i) => paragraphText(para).trim() === "" ? [] : [ i ])
    if (paras.length === 0)
        throw missing(pass, `text in '${step.label}' to animate by paragraph`)
    return paras.map((i, n) => ({ ...base, start: n === 0 ? step.start : "click", target: { spid, part: { kind: "para", st: i, end: i } } }))
}

/**  the frames the slide's placeholders without one of their own
     inherit (from its layout and master, as they are at this step)  */
const inheritedOf = async (pass: Pass): Promise<Inherited> => {
    const { layoutDoc, masterDoc } = await contextOf(pass)
    return inheritedXfrm(layoutDoc, masterDoc)
}

/**  set the preset geometry of a connector (its path before routing)  */
const setPreset = (cxn: Element, prst: string): void => {
    for (const geom of elements(cxn, "a:prstGeom"))
        geom.setAttribute("prst", prst)
}

/**  put a shape into the slide's shape tree, in front (before the tree's
     extension list), unless it is in already  */
const enter = (slide: Document, shape: Element): void => {
    const spTree = firstElement(slide, "p:spTree")
    if (shape.parentNode === null && spTree !== null)
        spTree.insertBefore(shape, elements(spTree, "p:extLst").find((el) => el.parentNode === spTree) ?? null)
}

/**
 *  Apply every planned edit of one slide in a single parse/serialize pass:
 *  the steps of its plan entry replayed in order, then what the steps
 *  leave to the end -- the animations of the shapes that left, notes text
 *  replacements, hyperlinks, visibility, links to removed slides,
 *  repairs.
 *
 *  @param pkg - the deck package
 *  @param work - the slide and its plan entry
 *  @returns what was repaired on the slide (input defects), the images
 *           replaced or adopted and the text replacements
 *  @throws PptcError E_ADDR_NOTFOUND when an addressed shape is missing
 */
export const editSlide = async (pkg: Package, work: SlideWork): Promise<SlideEdited> => {
    const { part, entry } = work
    const slide = await pkg.xml(part)
    const rels = await pkg.rels(part)
    const pass: Pass = {
        pkg, work, part, slide, rels, unused: new Set(), forced: new Set(), gone: new Set(),
        images: new Set(pkg.targets(part, rels).filter((t) => t.kind === "image").map((t) => t.id)),
        swaps: [], charts: [], diagrams: [], shown: new Map(), relaid: null, bands: [], copies: new Map(), replaced: [], runImages: false,
        notesReplaces: [], notesSet: false, placed: null, context: null, renamed: new Map(), animRefs: [],
        cleared: [], effects: effectList(slide), seqOffsets: new Map(), along: new Map()
    }
    for (const step of entry.steps)
        await (REPLAY[step.kind] as StepHandler<SlideStep["kind"]>)(pass, step)

    /*  the images of the placeholders a layout change removed or cloned:
        as a footer-band placeholder's (content guard)  */
    const relaid = pass.relaid
    const bands = relaid === null ? pass.bands : [ { images: relaid.images, removed: pkg.targets(part, rels)
        .filter((t) => t.kind === "image" && t.target !== null && relaid.refs.has(t.id)).map((t) => t.target as string) },
    ...pass.bands ]

    /*  exactly the animations of the removed shapes go, and the effects
        of an element on the paragraphs, series and categories it no
        longer has once an op set its text or chart data; a sound only
        they (or the effects an animation step removed) used goes with
        its relationship (legitimately gone content)  */
    const { unused, forced, gone } = pass
    const animated = [ ...pass.cleared, ...gone.size === 0 ? [] : dropAnimations(slide, (spid) => gone.has(spid)) ]
    for (const trim of entry.trims) {
        const shape = typeof trim.target === "string" ? shapeNamed(pass, trim.target) : pass.placed?.get(trim.target) ?? null
        if (shape !== null)
            animated.push(...trimAnimations(slide, idOfShape(shape), trim))
    }
    const still = new Set(slide.documentElement === null ? [] : relRefs(slide.documentElement).map((ref) => ref.attr.value))
    const animReleased = [ ...new Set(animated) ].filter((id) => !still.has(id))
    animReleased.forEach((id) => unused.add(id))

    /*  text.replace in the notes the apply leaves as they are (a slide
        gets its own copy of shared notes)  */
    let notesReplaced = 0
    if (!pass.notesSet && (work.sharedNotes || pass.notesReplaces.length > 0)) {
        const copy = await unshareNotes(pkg, part, rels)
        if (copy !== null && pass.notesReplaces.length > 0) {
            const notes = await pkg.xml(copy)
            for (const replace of pass.notesReplaces) {
                const count = replaceNotes(notes, replace)
                pass.replaced.push({ op: replace.op, count })
                notesReplaced += count
            }
            pkg.write(copy, notes)
        }
    }

    /*  generated elements, hyperlinks, visibility, links, repairs  */
    for (const shape of pass.placed?.values() ?? [])
        enter(slide, shape)

    /*  the moves along connectors: where the element ends, by the routed
        geometry the planner does not know -- in the end picture of each
        sequence that moved it (where that sequence's moves leave it),
        unless it leaves that picture (the sequence's last effect of it is
        an exit; another sequence's exit does not count: a button may
        never be clicked)  */
    const endsOverText: SlideEdited["endsOverText"] = []
    const timing = pass.along.size === 0 ? null : readTiming(slide)
    const effectsOf = (seq: Element | "main"): ReadEffect[] => timing === null ? [] : seq === "main" ? timing.main
        : timing.triggers.find((t) => t.spid === idOfShape(seq))?.effects ?? []
    for (const [ shape, { label, seqs } ] of pass.along) {
        if (!onSlide(slide, shape))
            continue
        const spid = idOfShape(shape)
        for (const seq of seqs) {
            const last = effectsOf(seq).findLast((e) => e.target !== null && e.target.spid === spid && e.target.part === null)
            const covers = last?.cls === "exit" ? []
                : coveredAtEnd(shape, pass.seqOffsets.get(seq)?.get(shape) ?? { x: 0, y: 0 }, await inheritedOf(pass))
            if (covers.length > 0) {
                endsOverText.push({ element: label, covers })
                break
            }
        }
    }
    wireHyperlinks(pkg, part, slide, rels, work.links)
    setSlideVisibility(slide, entry.hidden)
    if (entry.transition !== null)
        writeTransition(slide, entry.transition, (rid) => pkg.targets(part, rels).some((r) => r.id === rid
            && (r.target === null || pkg.has(r.target))))
    dropLinksToRemoved(pkg, part, slide, rels, work.removed)
    const dropped = repairRels(pkg, part, slide, rels, unused, forced).filter((id) => !unused.has(id) && !forced.has(id))
    const repaired = repairContent(pkg, part, slide, rels)
    /*  the animations written: their shapes' ids as the repairs left them  */
    for (const { node, shape } of pass.animRefs)
        if (shape.parentNode !== null)
            node.setAttribute("spid", idOfShape(shape))
    if (dropped.length > 0)
        repaired.actions.unshift(`dropped relationships ${dropped.join(",")}`)
    /*  the pictures that got a new image and are still on the slide,
        by their ids as the repairs left them (content guard)  */
    const pictures = [ ...pass.shown ].filter(([ shape ]) => onSlide(slide, shape))
        .map(([ shape, image ]) => ({ id: idOfShape(shape), image }))
    pkg.write(part, slide)
    pkg.writeRels(part, rels)

    /*  a footer-band placeholder's images: the layout's come, the
        removed placeholder's may go  */
    const digestOf = async (image: string): Promise<string[]> => {
        const file = pkg.zip.file(image)
        return file === null ? [] : [ digestBytes(await file.async("nodebuffer")) ]
    }
    const adopted: ImageSwap[] = []
    for (const band of bands) {
        const from: string[] = []
        for (const image of band.removed)
            from.push(...await digestOf(image))
        const to: string[] = []
        for (const image of band.images)
            to.push(...await digestOf(image))
        if (to.length === 0 && from.length > 0)
            adopted.push({ from, to: null })
        to.forEach((hash, i) => adopted.push({ from: i === 0 ? from : [], to: hash }))
    }
    return { ...repaired, released: [ ...new Set([ ...repaired.released, ...animReleased ]) ], endsOverText, swaps: pass.swaps, pictures,
        charts: pass.charts, diagrams: pass.diagrams, adopted, replaced: pass.replaced, runImages: pass.runImages, notesReplaced }
}
