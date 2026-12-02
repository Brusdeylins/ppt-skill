/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/verify: static validation of a written deck against every known
**  PowerPoint "repair" trigger. This SHIPS with the engine (and therefore
**  with the skill bundle), so `apply` self-checks its own output on any
**  machine -- a structurally fine but repair-prompting file is never written.
**  The triggers of single parts come from engine/defects, the rule set the
**  engine repairs its input by; the package-level rules (slide list, content
**  types, notes ownership, app properties, orphans, the consistency of a
**  slide's animations) live here.
*/

import JSZip from "jszip"
import { readFileSync } from "node:fs"
import type { Document, Element } from "@xmldom/xmldom"
import { finding, notesOwner, partDefects, type Finding } from "./defects.js"
import { ASSET_PART, bytesOf, findPart, partText, relTargets, relsOwner, slideList, type Rel } from "./parts.js"
import { NS_R, childrenOf, decodeXml, elements, parseXml } from "./xml.js"
import { isEffectPar, partBeyond, targetOf, timingOf, type PartCounts } from "./timing.js"
import { NS_MC, isTransitionContent } from "./transition.js"
import { REL_AUTHORS, REL_COMMENTS } from "./comments.js"

/**  the element children of an element, by name  */
const childNames = (el: Element): string[] => {
    const names: string[] = []
    for (let n = el.firstChild; n !== null; n = n.nextSibling)
        if (n.nodeType === 1)
            names.push(n.nodeName)
    return names
}

/**  a deck as the rules see it: every XML part parsed once  */
interface Deck {
    zip: JSZip
    /**  the part names ([trash]/ excluded)  */
    names: Set<string>
    /**  the parsed XML parts  */
    docs: Map<string, Document>
    /**  the relationships by owning part ("" for the package)  */
    rels: Map<string, Rel[]>
}

/**  the slide parts of the deck  */
const slideNames = (deck: Deck): string[] =>
    [ ...deck.names ].filter((n) => /^ppt\/slides\/[^/]+\.xml$/.test(n))

/**  every XML part must be well-formed (parses the deck for the rules)  */
const parseDeck = async (zip: JSZip, findings: Finding[]): Promise<Deck> => {
    /*  parts under the reserved OPC folder [trash]/ are logically deleted
        (PowerPoint incremental save, co-authoring), carry no content type
        by design and are ignored by PowerPoint -- and by every rule  */
    const names = new Set(Object.keys(zip.files).filter((n) => !n.endsWith("/") && !n.startsWith("[trash]/")))
    const docs = new Map<string, Document>()
    for (const n of names)
        if (n.endsWith(".xml") || n.endsWith(".rels"))
            try {
                docs.set(n, parseXml(decodeXml(await (zip.file(n) as JSZip.JSZipObject).async("uint8array")), true))
            }
            catch (err) {
                findings.push(finding("malformed", n, `malformed XML (${String(err).slice(0, 80)})`))
            }
    const rels = new Map<string, Rel[]>()
    for (const [ n, doc ] of docs)
        if (n.endsWith(".rels"))
            rels.set(findPart(zip, relsOwner(n)) ?? relsOwner(n), relTargets(findPart(zip, relsOwner(n)) ?? relsOwner(n), doc, zip))
    return { zip, names, docs, rels }
}

/**  the triggers of every single part (engine/defects): duplicate or dead
     relationships, references to missing relationships, duplicate shape
     ids on slides  */
const partRules = (deck: Deck): Finding[] => {
    const owners = new Set([ ...deck.rels.keys(), ...[ ...deck.docs.keys() ].filter((n) => n.endsWith(".xml")) ])
    return [ ...owners ].flatMap((part) => partDefects({
        part: part === "" ? "_rels/.rels" : part, doc: deck.docs.get(part) ?? null, rels: deck.rels.get(part) ?? []
    }, (p) => deck.names.has(p)))
}

/**  content-type overrides: no dead parts, no duplicates; every part
     covered by a default or an override  */
const contentTypeRules = (deck: Deck): Finding[] => {
    const ct = deck.docs.get("[Content_Types].xml")
    if (ct === undefined)
        return []
    const findings: Finding[] = []
    const seen = new Set<string>()
    for (const o of elements(ct, "Override").map((el) => (el.getAttribute("PartName") ?? "").replace(/^\//, ""))) {
        if (findPart(deck.zip, o) === null)
            findings.push(finding("ct-dead", "[Content_Types].xml", `override for missing part /${o}`))
        if (seen.has(o.toLowerCase()))
            findings.push(finding("ct-dup", "[Content_Types].xml", `duplicate override /${o}`))
        seen.add(o.toLowerCase())
    }
    const defaults = new Set(elements(ct, "Default").map((d) => (d.getAttribute("Extension") ?? "").toLowerCase()))
    for (const n of deck.names)
        if (n !== "[Content_Types].xml" && !seen.has(n.toLowerCase()) && !defaults.has(n.split(".").pop()?.toLowerCase() ?? ""))
            findings.push(finding("ct-none", n, "no content type (neither default nor override)"))
    return findings
}

/**  the slide list: every sldId unique and resolving to its own slide part,
     every slide relationship and slide part in the list; the schema order
     of the presentation; sections referencing existing slides  */
const slideListRules = (deck: Deck): Finding[] => {
    const pres = deck.docs.get("ppt/presentation.xml")
    const root = pres?.documentElement ?? null
    if (pres === undefined || root === null)
        return []
    const findings: Finding[] = []
    const presRels = deck.rels.get("ppt/presentation.xml") ?? []
    const sldIds = slideList(deck.zip, pres, presRels).map((s) => ({ ...s, rid: s.el.getAttribute("r:id") ?? "", id: String(s.id) }))
    const slides: string[] = []
    const ids = new Set<string>()
    for (const { id, rid, part } of sldIds) {
        if (part === null || !deck.names.has(part))
            findings.push(finding("sldid-unresolved", "ppt/presentation.xml", `sldId ${rid} does not resolve to a slide part`))
        else if (slides.includes(part))
            findings.push(finding("sldid-twice", "ppt/presentation.xml", `sldId ${rid} lists slide ${part} a second time`))
        else
            slides.push(part)
        if (ids.has(id))
            findings.push(finding("sldid-dup", "ppt/presentation.xml", `sldId id ${id} is used twice`))
        ids.add(id)
    }
    const listed = new Set(sldIds.map((s) => s.rid))
    for (const r of presRels)
        if (r.kind === "slide" && !listed.has(r.id))
            findings.push(finding("slide-rel-dangling", "ppt/_rels/presentation.xml.rels", `dangling slide relationship ${r.id} (no sldId references it)`))
    for (const n of slideNames(deck))
        if (!slides.includes(n))
            findings.push(finding("slide-unlisted", n, "slide part not in the slide list"))

    /*  CT_Presentation is an ordered sequence: master id lists precede
        sldIdLst, sldSz precedes notesSz  */
    const seq = childNames(root)
    const before = (a: string, b: string): boolean =>
        !seq.includes(a) || !seq.includes(b) || seq.indexOf(a) < seq.indexOf(b)
    for (const lst of [ "p:notesMasterIdLst", "p:handoutMasterIdLst" ])
        if (!before(lst, "p:sldIdLst"))
            findings.push(finding("pres-order", "ppt/presentation.xml", `${lst.slice(2)} appears after sldIdLst (schema order violated)`))
    if (!before("p:sldSz", "p:notesSz"))
        findings.push(finding("pres-order", "ppt/presentation.xml", "sldSz appears after notesSz (schema order violated)"))
    for (const ref of elements(pres, "p14:sldId"))
        if (!ids.has(ref.getAttribute("id") ?? ""))
            findings.push(finding("section-ref", "ppt/presentation.xml", `section references removed slide id ${ref.getAttribute("id") ?? ""}`))
    return findings
}

/**  docProps/app.xml declares the real slide count and a matching title
     list: a deck claiming fewer slides than it has makes PowerPoint demand
     a repair (element content only, read as text)  */
const appRules = async (deck: Deck): Promise<Finding[]> => {
    if (!deck.names.has("docProps/app.xml"))
        return []
    const findings: Finding[] = []
    const app = await partText(deck.zip, "docProps/app.xml")
    const slideCount = elements(deck.docs.get("ppt/presentation.xml") ?? parseXml("<x/>"), "p:sldId").length
    const declared = /<Slides>(\d+)<\/Slides>/.exec(app)
    if (declared !== null && Number(declared[1]) !== slideCount)
        findings.push(finding("app-slides", "docProps/app.xml", `declares ${declared[1]} slides, deck has ${slideCount}`))
    const hp = /<HeadingPairs>([\s\S]*?)<\/HeadingPairs>/.exec(app)
    const tp = /<TitlesOfParts>([\s\S]*?)<\/TitlesOfParts>/.exec(app)
    if (hp !== null && tp !== null) {
        const sum = [ ...(hp[1] ?? "").matchAll(/<vt:i4>(\d+)<\/vt:i4>/g) ].reduce((a, m) => a + Number(m[1]), 0)
        const entries = [ ...(tp[1] ?? "").matchAll(/<vt:lpstr>/g) ].length
        if (sum !== entries)
            findings.push(finding("app-titles", "docProps/app.xml", `HeadingPairs sum ${sum} != TitlesOfParts ${entries}`))
    }
    return findings
}

/**  a notes part belongs to exactly one slide, the one it names  */
const notesRules = (deck: Deck): Finding[] => {
    const findings: Finding[] = []
    const users = new Map<string, string[]>()
    for (const slide of slideNames(deck))
        for (const r of deck.rels.get(slide) ?? [])
            if (r.kind === "notesSlide" && r.target !== null && deck.names.has(r.target)) {
                users.set(r.target, [ ...users.get(r.target) ?? [], slide ])
                const owner = notesOwner({ part: r.target, doc: deck.docs.get(r.target) ?? null, rels: deck.rels.get(r.target) ?? [] })
                if (owner !== slide)
                    findings.push(finding("notes-owner", slide, `its notes part ${r.target} belongs to ${owner ?? "no slide"}`))
            }
    for (const [ part, slides ] of users)
        if (slides.length > 1)
            findings.push(finding("notes-shared", part, `referenced by ${slides.length} slides (must be 1:1)`))
    return findings
}

/**  charts, SmartArt, embeddings and media are reachable from some part
     (orphans accumulate over applies and bloat or break the file)  */
const orphanRules = (deck: Deck): Finding[] => {
    const live = new Set([ ...deck.rels.values() ].flat().map((r) => r.target))
    return [ ...deck.names ].filter((n) => ASSET_PART.test(n) && !n.includes("/_rels/") && !live.has(n))
        .map((n) => finding("orphan", n, "orphan asset (not referenced from any part)"))
}

/**  what a slide's shape has that an effect can animate a part of: the
     paragraphs of its text, the series and categories of its chart (as
     its part caches them); null when the shape is missing  */
const partCounts = (deck: Deck, part: string, doc: Document, spid: string): PartCounts | null => {
    const shape = elements(doc, "p:cNvPr").find((c) => c.getAttribute("id") === spid)?.parentNode?.parentNode as Element | undefined
    if (shape === undefined)
        return null
    const body = childrenOf(shape, [ "p:txBody" ])[0]
    const counts: PartCounts = { paragraphs: body === undefined ? 0 : childrenOf(body, [ "a:p" ]).length }
    const rid = elements(shape, "c:chart")[0]?.getAttributeNS(NS_R, "id") ?? null
    const chartPart = rid === null ? null : (deck.rels.get(part) ?? []).find((r) => r.id === rid)?.target ?? null
    const chart = chartPart === null ? undefined : deck.docs.get(chartPart)
    if (chart !== undefined) {
        const series = elements(chart, "c:ser")
        counts.series = series.length
        const categories = elements(elements(series[0] ?? chart, "c:cat")[0] ?? chart, "c:ptCount")[0]?.getAttribute("val") ?? null
        if (series.length > 0 && categories !== null)
            counts.categories = Number(categories)
    }
    return counts
}

/**  a slide's animations hang together: every time node id once, every
     build entry with an effect of its shape and build group -- or an
     effect of its shape without a build group, as PowerPoint saves the
     effect of a group's child (it keeps the build entry) --, every effect
     on a part of a shape on one it has: a paragraph of its text, a
     series or category of its chart  */
const timingRules = (deck: Deck): Finding[] => {
    const findings: Finding[] = []
    for (const part of slideNames(deck)) {
        const doc = deck.docs.get(part)
        const timing = doc === undefined ? null : timingOf(doc)
        if (timing === null)
            continue
        const ids = elements(timing, "p:cTn").map((c) => c.getAttribute("id") ?? "")
        for (const id of new Set(ids.filter((id, i) => ids.indexOf(id) !== i)))
            findings.push(finding("timing-ids", part, `animation time node id ${id} is used twice`))
        const groups = new Set(elements(timing, "p:par").filter(isEffectPar).flatMap((par) => {
            const grp = childrenOf(par, [ "p:cTn" ])[0]?.getAttribute("grpId") ?? "*"
            return elements(par, "p:spTgt").map((t) => `${t.getAttribute("spid") ?? ""}|${grp}`)
        }))
        for (const bld of childrenOf(elements(timing, "p:bldLst")[0] ?? null))
            if (!groups.has(`${bld.getAttribute("spid") ?? ""}|${bld.getAttribute("grpId") ?? ""}`)
                && !groups.has(`${bld.getAttribute("spid") ?? ""}|*`))
                findings.push(finding("timing-build", part,
                    `build entry of shape id ${bld.getAttribute("spid") ?? ""} (group ${bld.getAttribute("grpId") ?? ""}) has no effect`))
        const counted = new Map<string, PartCounts | null>()
        for (const par of elements(timing, "p:par").filter(isEffectPar)) {
            const beyond = new Set<string>()
            for (const { spid, part: sub } of elements(par, "p:spTgt").map(targetOf)) {
                if (sub === null || sub.kind === "bg")
                    continue
                if (!counted.has(spid))
                    counted.set(spid, partCounts(deck, part, doc as Document, spid))
                const counts = counted.get(spid) ?? null
                if (counts !== null && partBeyond(sub, counts))
                    beyond.add(sub.kind === "para"
                        ? `an animation effect of shape id ${spid} targets paragraph ${sub.end}, the shape has ${counts.paragraphs ?? 0}`
                        : `an animation effect of shape id ${spid} targets series ${sub.series} / category ${sub.category}, the chart has `
                            + `${counts.series ?? 0} series and ${counts.categories ?? "?"} categories`)
            }
            beyond.forEach((text) => findings.push(finding("timing-range", part, text)))
        }
    }
    return findings
}

/**  a slide's transition is well-formed: at most one, where the schema
     puts it (after the colour mapping, before the timing and the
     extensions); one held by an `mc:AlternateContent` has a transition
     in each branch and declares the prefixes its choice requires; the
     prefixes the slide lets a reader ignore (`mc:Ignorable`) are declared  */
const transitionRules = (deck: Deck): Finding[] => {
    const findings: Finding[] = []
    for (const part of slideNames(deck)) {
        const root = deck.docs.get(part)?.documentElement ?? null
        if (root === null)
            continue
        const ignorable = root.getAttributeNS(NS_MC, "Ignorable") ?? ""
        for (const prefix of ignorable.split(/\s+/).filter((p) => p !== ""))
            if (root.lookupNamespaceURI(prefix) === null)
                findings.push(finding("mc-ignorable", part, `mc:Ignorable names the undeclared prefix '${prefix}'`))
        const kids = childrenOf(root)
        const held = kids.filter((el) => el.nodeName === "p:transition" || isTransitionContent(el))
        if (held.length > 1)
            findings.push(finding("transition-twice", part, `${held.length} slide transitions`))
        const node = held[0]
        if (node === undefined)
            continue
        const at = kids.indexOf(node)
        if (kids.slice(at + 1).some((el) => [ "p:cSld", "p:clrMapOvr" ].includes(el.nodeName))
            || kids.slice(0, at).some((el) => [ "p:timing", "p:extLst" ].includes(el.nodeName)))
            findings.push(finding("transition-place", part, "the slide transition is out of the schema order "
                + "(cSld, clrMapOvr, transition, timing, extLst)"))
        if (node.nodeName === "p:transition")
            continue
        for (const branch of childrenOf(node)) {
            if (childrenOf(branch, [ "p:transition" ]).length !== 1)
                findings.push(finding("transition-branch", part, `the ${branch.nodeName} of the slide transition holds `
                    + `${childrenOf(branch, [ "p:transition" ]).length} transitions`))
            for (const prefix of (branch.getAttribute("Requires") ?? "").split(/\s+/).filter((p) => p !== ""))
                if (branch.lookupNamespaceURI(prefix) === null)
                    findings.push(finding("transition-requires", part, `the slide transition requires the undeclared prefix '${prefix}'`))
        }
    }
    return findings
}

/**  modern review comments hang together: every comment and reply names
     an author of the deck's authors part, its id once in the deck (a
     GUID names one comment), and a slide's comment part is the one its
     extension list names  */
const commentRules = (deck: Deck): Finding[] => {
    const findings: Finding[] = []
    const authorsPart = (deck.rels.get("ppt/presentation.xml") ?? []).find((r) => r.el.getAttribute("Type") === REL_AUTHORS)?.target ?? null
    const authorsDoc = authorsPart === null ? undefined : deck.docs.get(authorsPart)
    const authors = new Set((authorsDoc === undefined ? [] : elements(authorsDoc, "p188:author")).map((a) => a.getAttribute("id") ?? ""))
    const ids = new Set<string>()
    const seen = new Set<string>()
    for (const slide of slideNames(deck))
        for (const rel of (deck.rels.get(slide) ?? []).filter((r) => r.el.getAttribute("Type") === REL_COMMENTS)) {
            const doc = rel.target === null ? undefined : deck.docs.get(rel.target)
            if (doc === undefined || rel.target === null)
                continue
            for (const cm of seen.has(rel.target) ? [] : [ ...elements(doc, "p188:cm"), ...elements(doc, "p188:reply") ]) {
                const id = cm.getAttribute("id") ?? ""
                if (ids.has(id))
                    findings.push(finding("comment-id", rel.target, `comment id ${id} is used twice`))
                ids.add(id)
                if (!authors.has(cm.getAttribute("authorId") ?? ""))
                    findings.push(finding("comment-author", rel.target, `comment ${id} names an author the deck's authors part lacks`))
            }
            seen.add(rel.target)
            const slideDoc = deck.docs.get(slide)
            const named = (slideDoc === undefined ? [] : elements(slideDoc, "p188:commentRel")).map((r) => r.getAttribute("r:id"))
            if (!named.includes(rel.id))
                findings.push(finding("comment-rel", slide, `its comment part ${rel.target} is not named by the slide's extension list`))
        }
    return findings
}

/**
 *  The repair triggers of an opened archive, structured.
 *
 *  @param zip - the loaded .pptx archive
 *  @param before - optional pre-apply archive to detect overwritten media
 *  @returns the findings; empty when the deck is clean
 */
export const findDefects = async (zip: JSZip, before?: JSZip): Promise<Finding[]> => {
    /*  without [Content_Types].xml there is no OPC package to check (an
        interleaved "piece" save stores it fragmented)  */
    if (zip.file("[Content_Types].xml") === null)
        return [ finding("ct-missing", "[Content_Types].xml", "part missing (not a flat OPC package)") ]
    const findings: Finding[] = []
    const deck = await parseDeck(zip, findings)
    findings.push(...partRules(deck), ...contentTypeRules(deck), ...slideListRules(deck),
        ...await appRules(deck), ...notesRules(deck), ...orphanRules(deck), ...timingRules(deck), ...transitionRules(deck),
        ...commentRules(deck))

    /*  with the pre-apply archive: a media file kept under its name must keep
        its bytes, or another slide silently shows the new image  */
    if (before !== undefined)
        for (const n of Object.keys(before.files).filter((f) => f.startsWith("ppt/media/") && !f.endsWith("/"))) {
            const now = await bytesOf(zip, n)
            if (now !== null && !now.equals(await bytesOf(before, n) as Buffer))
                findings.push(finding("media-overwritten", n, "existing media file overwritten with different content"))
        }
    return findings
}

/**
 *  Validate an opened archive for the known PowerPoint repair triggers.
 *
 *  @param zip - the loaded .pptx archive
 *  @returns list of human-readable findings; empty when the deck is clean
 */
export const verifyArchive = async (zip: JSZip): Promise<string[]> =>
    (await findDefects(zip)).map((f) => f.text)

/**
 *  Validate a deck given its bytes.
 *
 *  @param bytes - the .pptx contents
 *  @returns list of findings; empty when clean
 */
export const verifyBytes = async (bytes: Buffer): Promise<string[]> =>
    await verifyArchive(await JSZip.loadAsync(bytes))

/**
 *  Validate a deck file on disk.
 *
 *  @param file - path of the .pptx to check
 *  @returns list of findings; empty when clean
 */
export const verifyFile = async (file: string): Promise<string[]> =>
    await verifyBytes(readFileSync(file))
