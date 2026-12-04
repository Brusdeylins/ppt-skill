/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/inplace/comments: comment.add in the package, after the slide
**  list is written (a comment names its slide by sldId): the authors part
**  (`ppt/authors.xml`, related from the presentation; an author is
**  found by name, else added with a fresh GUID), the slide's modern
**  comment part (related from the slide and named by the slide's
**  extension list, with its content type), the comments and replies in
**  op order -- as PowerPoint writes them: a GUID and creation time each,
**  the slide moniker of the slide (its sldId and creation id, which a
**  slide without one gets). A slide copy gets a creation id of its own,
**  its comments are its own: fresh GUIDs, monikers naming the copy. The
**  input's comments with a GUID an earlier slide's carries are repaired
**  first (fresh GUIDs).
*/

import { createHash, randomUUID } from "node:crypto"
import type { Document, Element } from "@xmldom/xmldom"
import type { PlannedComment, SlidePlanEntry } from "../../core/ops/registry.js"
import { CT_AUTHORS, CT_COMMENTS, EXT_COMMENTS, NS_P188, NS_PC, REL_AUTHORS, REL_COMMENTS } from "../comments.js"
import { relTarget } from "../parts.js"
import { setBodyText } from "../text.js"
import { NS_A, NS_P, NS_R, childrenOf, elements, parseXml } from "../xml.js"
import type { Package } from "./package.js"

/**  the namespace of PowerPoint 2010's slide extensions (`p14:creationId`)  */
const NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"

/**  the URI of the slide extension holding its creation id  */
const EXT_CREATION = "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"

/**  an empty part of the modern comments namespace  */
const emptyPart = (root: string): Document => parseXml("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
    + `<p188:${root} xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p188="${NS_P188}"/>`)

/**  a fresh GUID in braces, upper case (as PowerPoint writes them)  */
const guid = (): string => `{${randomUUID().toUpperCase()}}`

/**  the extension of a slide's extension list with a URI, created at the
     end of the list (and the list after the slide's other children) when
     missing  */
const slideExt = (slide: Document, uri: string): Element => {
    const root = slide.documentElement as Element
    let list = childrenOf(root, [ "p:extLst" ])[0]
    if (list === undefined) {
        list = slide.createElementNS(NS_P, "p:extLst")
        root.appendChild(list)
    }
    let ext = childrenOf(list, [ "p:ext" ]).find((e) => e.getAttribute("uri") === uri)
    if (ext === undefined) {
        ext = slide.createElementNS(NS_P, "p:ext")
        ext.setAttribute("uri", uri)
        list.appendChild(ext)
    }
    return ext
}

/**  the creation id of a slide (`p14:creationId`), given one derived from
     its part and sldId when it has none  */
const creationId = (slide: Document, part: string, sldId: number): string => {
    const found = elements(slide, "p14:creationId")[0]?.getAttribute("val") ?? ""
    if (/^\d+$/.test(found))
        return found
    const val = String(createHash("sha1").update(`${part}:${sldId}`).digest().readUInt32BE(0) || 1)
    const ext = slideExt(slide, EXT_CREATION)
    const id = slide.createElementNS(NS_P14, "p14:creationId")
    id.setAttribute("val", val)
    ext.appendChild(id)
    return val
}

/**  a comment's or reply's body: its text, a paragraph per line  */
const commentBody = (doc: Document, text: string, lang: string): Element => {
    const txBody = doc.createElementNS(NS_P188, "p188:txBody")
    txBody.appendChild(doc.createElementNS(NS_A, "a:bodyPr"))
    txBody.appendChild(doc.createElementNS(NS_A, "a:lstStyle"))
    setBodyText(txBody, text, false, lang)
    return txBody
}

/**  the deck's authors part, created and related from the presentation
     when it has none  */
const authorsOf = async (pkg: Package): Promise<{ part: string, doc: Document }> => {
    const presRels = await pkg.rels("ppt/presentation.xml")
    const found = pkg.targets("ppt/presentation.xml", presRels).find((t) => t.el.getAttribute("Type") === REL_AUTHORS)?.target ?? null
    if (found !== null && pkg.has(found))
        return { part: found, doc: await pkg.xml(found) }
    const part = pkg.has("ppt/authors.xml") ? pkg.alloc.part("ppt", "authors", ".xml") : "ppt/authors.xml"
    pkg.addRel(presRels, REL_AUTHORS, relTarget("ppt/presentation.xml", part))
    pkg.writeRels("ppt/presentation.xml", presRels)
    await pkg.typeAs(part, CT_AUTHORS)
    return { part, doc: emptyPart("authorLst") }
}

/**  the id of an author by name, added to the authors part when new  */
const authorId = (authors: Document, comment: PlannedComment): string => {
    const known = elements(authors, "p188:author").find((a) => a.getAttribute("name") === comment.author)
    if (known !== undefined)
        return known.getAttribute("id") ?? ""
    const author = authors.createElementNS(NS_P188, "p188:author")
    const id = guid()
    author.setAttribute("id", id)
    author.setAttribute("name", comment.author)
    author.setAttribute("initials", comment.initials)
    author.setAttribute("userId", comment.author)
    author.setAttribute("providerId", "None")
    authors.documentElement?.appendChild(author)
    return id
}

/**  point the slide monikers of a comment part at a slide (its creation
     id and sldId)  */
const retargetMonikers = (doc: Document, cId: string, sldId: number): void => {
    for (const mk of elements(doc, "pc:sldMk")) {
        mk.setAttribute("cId", cId)
        mk.setAttribute("sldId", String(sldId))
    }
}

/**
 *  Give a slide copy a creation id of its own: PowerPoint identifies a
 *  slide by it (comment monikers, Morph, "Reuse Slides"), a copy sharing
 *  its source's is two slides in one. The new id is derived from the
 *  copy's part and sldId and its source's id -- the same input, the same
 *  id -- and differs from every other slide's (`taken`, which it joins). A
 *  copy of a slide without one stays without one.
 *
 *  @param pkg - the deck package
 *  @param part - the copy's slide part
 *  @param sldId - the copy's slide id
 *  @param taken - the creation ids of the deck's slides
 */
const renewCreationId = async (pkg: Package, part: string, sldId: number, taken: Set<string>): Promise<void> => {
    const slide = await pkg.xml(part)
    const id = elements(slide, "p14:creationId")[0]
    const old = id?.getAttribute("val") ?? ""
    if (id === undefined || !/^\d+$/.test(old))
        return
    let val = createHash("sha1").update(`copy:${part}:${sldId}:${old}`).digest().readUInt32BE(0)
    while (val === 0 || taken.has(String(val)))
        val = (val + 1) % 0x100000000
    id.setAttribute("val", String(val))
    taken.add(String(val))
    pkg.write(part, slide)
}

/**  give the comments and replies of a comment part (those with one of
     the `only` GUIDs, when given) fresh GUIDs, every attribute naming one
     of the old ones (a reply's link to its comment) the new one  */
const renewIds = (doc: Document, only?: Set<string>): void => {
    const renewed = new Map<string, string>()
    for (const cm of [ ...elements(doc, "p188:cm"), ...elements(doc, "p188:reply") ]) {
        const id = cm.getAttribute("id") ?? ""
        if (id !== "" && !renewed.has(id) && (only === undefined || only.has(id)))
            renewed.set(id, guid())
    }
    const walk = (el: Element): void => {
        for (const attr of Array.from(el.attributes)) {
            const id = renewed.get(attr.value)
            if (id !== undefined)
                el.setAttribute(attr.name, id)
        }
        childrenOf(el).forEach(walk)
    }
    if (doc.documentElement !== null)
        walk(doc.documentElement)
}

/**  the comments a slide copy carries are comments of their own: fresh
     GUIDs (as PowerPoint's duplicate gives them; a GUID names one
     comment in the whole deck) and slide monikers naming the copy, not
     its source  */
const retarget = async (pkg: Package, part: string, sldId: number): Promise<void> => {
    const rels = await pkg.rels(part)
    const cmPart = pkg.targets(part, rels).find((t) => t.el.getAttribute("Type") === REL_COMMENTS)?.target ?? null
    if (cmPart === null || !pkg.has(cmPart))
        return
    const slide = await pkg.xml(part)
    const found = elements(slide, "p14:creationId")[0]?.getAttribute("val") ?? null
    const cId = found !== null && /^\d+$/.test(found) ? found : creationId(slide, part, sldId)
    const doc = await pkg.xml(cmPart)
    renewIds(doc)
    retargetMonikers(doc, cId, sldId)
    if (found === null)
        pkg.write(part, slide)
    pkg.write(cmPart, doc)
}

/**  what the repair of a slide's comment part renewed: the GUIDs that
     an earlier slide's comments carry too, and whether the slide got a
     creation id of its own (it carried an earlier slide's)  */
export interface RenewedComments {
    ids: string[]
    creationId: boolean
}

/**
 *  Repair the review comments whose GUID a comment or reply of an earlier
 *  slide carries (a GUID names one comment in the deck; pptc 1.2's slide
 *  copies kept their source's): the later ones get fresh GUIDs, a reply's
 *  link to its comment along; such a copy's slide gets a creation id of
 *  its own when it carries an earlier slide's, and the slide monikers of
 *  its comments name it (its sldId and creation id) -- before the edits,
 *  so the parts of the slides no op touches keep the repaired bytes.
 *
 *  @param pkg - the deck package
 *  @param slides - the input slides in slide list order: part and sldId
 *  @returns the comment parts repaired, with what each repair renewed
 */
export const renewDuplicateIds = async (pkg: Package, slides: { part: string, sldId: number }[]):
    Promise<Map<string, RenewedComments>> => {
    const seen = new Set<string>()
    const parts = new Set<string>()
    const repaired = new Map<string, RenewedComments>()
    /*  a GUID twice takes two comment parts  */
    if (Object.keys(pkg.zip.files).filter((f) => /^ppt\/comments\/[^/]+\.xml$/.test(f)).length < 2)
        return repaired
    /*  the creation ids of the slides, read once a part is repaired  */
    let creations: (string | null)[] | null = null
    const creationOf = async (part: string): Promise<string | null> => {
        try {
            return elements(await pkg.xml(part), "p14:creationId")[0]?.getAttribute("val") ?? null
        }
        catch {
            return null
        }
    }
    for (const [ i, { part, sldId } ] of slides.entries()) {
        /*  a part that does not parse is left as it is (verify names it)  */
        let doc: Document
        let cmPart: string | null
        try {
            const rels = await pkg.rels(part)
            cmPart = pkg.targets(part, rels).find((t) => t.el.getAttribute("Type") === REL_COMMENTS)?.target ?? null
            if (cmPart === null || parts.has(cmPart) || !pkg.has(cmPart))
                continue
            parts.add(cmPart)
            doc = await pkg.xml(cmPart)
        }
        catch {
            continue
        }
        const ids = [ ...elements(doc, "p188:cm"), ...elements(doc, "p188:reply") ].map((c) => c.getAttribute("id") ?? "")
            .filter((id) => id !== "")
        const twice = [ ...new Set(ids.filter((id) => seen.has(id))) ]
        if (twice.length > 0) {
            renewIds(doc, new Set(twice))

            /*  the copy's slide: a creation id of its own, its comments'
                monikers naming it  */
            creations ??= await Promise.all(slides.map(async (s) => await creationOf(s.part)))
            const own = creations[i] ?? null
            const earlier = own !== null && /^\d+$/.test(own) && creations.slice(0, i).includes(own)
            if (earlier) {
                const taken = new Set(creations.flatMap((c) => c === null ? [] : [ c ]))
                await renewCreationId(pkg, part, sldId, taken)
                creations[i] = await creationOf(part)
            }
            const slide = await pkg.xml(part)
            const found = elements(slide, "p14:creationId")[0]?.getAttribute("val") ?? null
            retargetMonikers(doc, found !== null && /^\d+$/.test(found) ? found : creationId(slide, part, sldId), sldId)
            if (found === null)
                pkg.write(part, slide)
            pkg.write(cmPart, doc)
            repaired.set(cmPart, { ids: twice, creationId: earlier })
        }
        for (const c of [ ...elements(doc, "p188:cm"), ...elements(doc, "p188:reply") ])
            seen.add(c.getAttribute("id") ?? "")
    }
    return repaired
}

/**
 *  Put the planned comments of every output slide into the package,
 *  after the slide list is written.
 *
 *  @param pkg - the deck package
 *  @param slides - the output slides in order: plan entry and part
 *  @param lang - the language of the comments' text
 */
export const writeComments = async (pkg: Package, slides: { entry: SlidePlanEntry, part: string }[], lang: string): Promise<void> => {
    const copy = (s: { entry: SlidePlanEntry, part: string }): boolean => s.entry.source.kind === "self" && s.part !== s.entry.source.part
    if (slides.every((s) => s.entry.comments.length === 0 && !copy(s)))
        return
    const sldIds = elements(await pkg.xml("ppt/presentation.xml"), "p:sldId").map((s) => Number(s.getAttribute("id") ?? "0"))

    /*  a copy gets a creation id of its own, its comments name the copy  */
    if (slides.some(copy)) {
        const taken = new Set<string>()
        for (const s of slides.filter((t) => !copy(t)))
            for (const id of elements(await pkg.xml(s.part), "p14:creationId"))
                taken.add(id.getAttribute("val") ?? "")
        for (const [ i, s ] of slides.entries())
            if (copy(s))
                await renewCreationId(pkg, s.part, sldIds[i] ?? 0, taken)
    }
    for (const [ i, s ] of slides.entries())
        if (copy(s))
            await retarget(pkg, s.part, sldIds[i] ?? 0)
    if (slides.every((s) => s.entry.comments.length === 0))
        return
    const authors = await authorsOf(pkg)
    /*  every comment and reply a creation time of its own, a millisecond
        apart in op order: PowerPoint orders a slide's comments by it (of
        one time it reorders them when it saves)  */
    const now = Date.now()
    let made = 0
    for (const [ i, { entry, part } ] of slides.entries()) {
        if (entry.comments.length === 0)
            continue
        const slide = await pkg.xml(part)
        const rels = await pkg.rels(part)
        let cmPart = pkg.targets(part, rels).find((t) => t.el.getAttribute("Type") === REL_COMMENTS)?.target ?? null
        let doc: Document
        if (cmPart !== null && pkg.has(cmPart))
            doc = await pkg.xml(cmPart)
        else {
            cmPart = pkg.alloc.part("ppt/comments", "modernComment", ".xml")
            const rid = pkg.addRel(rels, REL_COMMENTS, relTarget(part, cmPart))
            await pkg.typeAs(cmPart, CT_COMMENTS)
            const rel = slide.createElementNS(NS_P188, "p188:commentRel")
            rel.setAttributeNS(NS_R, "r:id", rid)
            const ext = slideExt(slide, EXT_COMMENTS)
            for (const old of childrenOf(ext))
                ext.removeChild(old)
            ext.appendChild(rel)
            doc = emptyPart("cmLst")
        }
        const sldId = sldIds[i] ?? 0
        const cId = creationId(slide, part, sldId)
        retargetMonikers(doc, cId, sldId)
        for (const comment of entry.comments) {
            const own = comment.replyTo === null
            const el = doc.createElementNS(NS_P188, own ? "p188:cm" : "p188:reply")
            el.setAttribute("id", guid())
            el.setAttribute("authorId", authorId(authors.doc, comment))
            el.setAttribute("created", new Date(now + made++).toISOString())
            if (own) {
                const monikers = doc.createElementNS(NS_PC, "pc:sldMkLst")
                monikers.appendChild(doc.createElementNS(NS_PC, "pc:docMk"))
                const mk = doc.createElementNS(NS_PC, "pc:sldMk")
                mk.setAttribute("cId", cId)
                mk.setAttribute("sldId", String(sldId))
                monikers.appendChild(mk)
                el.appendChild(monikers)
                el.appendChild(commentBody(doc, comment.text, lang))
                doc.documentElement?.appendChild(el)
                continue
            }
            el.appendChild(commentBody(doc, comment.text, lang))
            const cm = childrenOf(doc.documentElement, [ "p188:cm" ])[comment.replyTo as number] as Element
            let list = childrenOf(cm, [ "p188:replyLst" ])[0]
            if (list === undefined) {
                list = doc.createElementNS(NS_P188, "p188:replyLst")
                cm.insertBefore(list, childrenOf(cm, [ "p188:txBody", "p188:extLst" ])[0] ?? null)
            }
            list.appendChild(el)
        }
        pkg.write(cmPart, doc)
        pkg.write(part, slide)
        pkg.writeRels(part, rels)
    }
    pkg.write(authors.part, authors.doc)
}
