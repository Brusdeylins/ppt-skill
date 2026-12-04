/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/guard: semantic self-checks of an apply. verify.ts only proves the
**  output opens without a repair prompt; this module proves that every
**  touched slide still carries what the plan did NOT ask to change, and
**  (byte guard) that no part of an untouched slide changed at all. A part-naming or id slip
**  while copying, transplanting or repairing could move notes, images,
**  charts or embedded objects to another slide while the package stays
**  perfectly valid. A fingerprint of each such slide (notes text plus the
**  type and content hash of every related part) and of every layout/master
**  is compared before and after; a mismatch becomes a finding and the apply
**  fails atomically with E_INTEGRITY.
*/

import JSZip from "jszip"
import type { Document, Element } from "@xmldom/xmldom"
import { createHash } from "node:crypto"
import { RELS, bytesOf, optText, readRels, relIs, slideList } from "./parts.js"
import { NS_R, childOf, childrenOf, decodeXml, elements, firstElement, parseXml, serializeElement, serializeXml } from "./xml.js"
import { isEffectPar, partBeyond, sequences, targetOf, timingOf, type EffectTarget, type PartCounts } from "./timing.js"
import { REL_COMMENTS } from "./comments.js"
import { unlikeShapes } from "./smartart.js"
import { transitionNode } from "./transition.js"

/**  what the plan allows to change on one output slide  */
export interface SlideExpect {
    /**  source slide part in the input deck; null for new slides and for
         untouched ones (the engine's byte guard covers those)  */
    source: string | null
    /**  sldId and title of the output slide, for readable findings  */
    label: string
    /**  whether this apply sets the slide's notes  */
    notes: boolean
    /**  related parts: "same" (untouched), "grow" (elements added) or "any"  */
    assets: "same" | "grow" | "any"
    /**  for "grow": what the planned elements add -- images by content
         hash (`digestBytes` of the file), plus generated PNG fallbacks of
         SVG images and charts by count  */
    grow?: { images: string[], fallbacks: number, charts: number }
    /**  whether an op replaces a whole text body or removes a table row,
         or a text.replace removed a picture-filled run -- which may drop an
         inline picture (a picture bullet, a cell fill) legitimately  */
    textReplaced?: boolean
    /**  images an op put in place of others (el.set image) or brought in
         with layout content (footer, slide number, date): the new image
         (`to`, content hash) must come, the old ones (`from`) may go --
         `to` null: a removed footer-band placeholder's images may go  */
    replaced?: { from: string[], to: string | null }[]
    /**  the pictures an op gave a new image (el.set image), by their shape
         id on the output slide: each must show that image (content hash)
         -- the multiset of `replaced` alone passes an exchange of two
         images that never happened  */
    pictures?: PictureShown[]
    /**  relationship ids of the charts whose data an op rewrote (el.set
         `data`; a copy keeps its source's ids): the chart part and its
         embedded workbook may change, its other parts (style, colors,
         images) not  */
    charts?: string[]
    /**  relationship ids of the SmartArt parts (data, drawing) whose text
         a text.replace changed: only their runs may change -- the parts
         without their runs keep their content --, and a drawing shape
         that showed its node's text still does  */
    diagrams?: string[]
    /**  shape ids (of the source slide) of the connectors an op routes
         anew or gives a frame: only their geometry and glue may change;
         any other connector keeps both -- but the glue to a shape that
         left the slide  */
    connectors?: number[]
    /**  the animation changes an op makes on the slide: whether one
         appends effects, and which existing effects one may remove -- of a
         sequence (`main`, a trigger's shape id; null: every sequence) and
         of a target shape id (null: every target), as anim.clear and
         anim.set replace name them; with `beyond` only its effects on
         the paragraphs, series and categories the target no longer has
         (an op set its text or chart data), with `nth` only its effects
         of the sequence at these positions among them (0-based, by their
         first target: the rings of a removed packet). Absent: no animation op
         touches the slide -- no effect may appear or change. Either way
         an effect may go with its target or trigger shape, and every
         other effect keeps its XML, its sequence and its order  */
    timing?: { adds: boolean, clears: { seq: "main" | number | null, target: number | null, beyond?: PartCounts, nth?: number[] }[] }
    /**  whether a repair of the slide's content (a reference to a missing
         relationship, a dead animation target, a duplicate shape id) may
         have changed its animations -- they are not compared then  */
    timingRepaired?: boolean
    /**  whether an op sets the slide's transition (slide.add/slide.fill
         `transition`, slide.morph) or a repair of a dead reference may
         change it (a sound); otherwise its transition -- the
         `p:transition` or the `mc:AlternateContent` holding it -- keeps
         its XML  */
    transition?: boolean
    /**  the review comments and replies comment.add adds to the slide:
         exactly that many come, every comment and reply the slide had
         keeps its XML (a comment may gain replies); absent: the slide's
         comment part does not change  */
    comments?: number
    /**  the GUIDs of the slide's comments and replies a repair renewed as
         an earlier slide's comments carry them too (W_REPAIRED): its
         comments are compared by their places, those ids left out (and
         the fresh ones in their places), every other id kept  */
    commentsRenewed?: string[]
    /**  the groups ops form (their name, the input shape ids of the
         existing members) and ungroup (the group's id, the ids of what
         lay in it): the members lie in one group of that name, an
         ungrouped group is gone, every element of it stays. Absent or
         not: a group of the source no op ungroups stays a group while an
         element of it stays, a new group comes only by a name an op
         forms  */
    regroups?: ({ kind: "group", name: string, ids: number[] } | { kind: "ungroup", id: number, ids: number[] })[]
    /**  the arrival-ring helpers of anim.explain (shapes off the slide,
         no content of their own) the plan adds (`present`) or removes:
         exactly one top-level shape of that name, or none  */
    helpers?: { name: string, present: boolean }[]
    /**  relationship ids of the source slide whose content a named repair
         removed (W_REPAIRED) -- left out of its fingerprint  */
    released?: string[]
    /**  parts of the slide's content a repair changed (W_REPAIRED): in the
         input (`before`, source names) and the output (`after`) -- they
         count by kind, and the relationships their repair released
         (`released`) leave their children  */
    repaired?: { before: string[], after: string[], released: string[] }
}

/**  a picture that shows an image an op put in: its shape id and the
     image's content hash  */
export interface PictureShown {
    id: string
    image: string
}

/**  a part's text in canonical form (parsed and re-serialized), so that
     attribute quoting and entity spellings never matter to a regex  */
const canonText = async (zip: JSZip, part: string): Promise<string | null> => {
    const text = await optText(zip, part)
    if (text === null)
        return null
    try {
        return serializeXml(parseXml(text))
    }
    catch {
        return text
    }
}

/**  content hash of raw bytes, as `digest` computes it for binary parts  */
export const digestBytes = (bytes: Buffer): string =>
    createHash("sha1").update(bytes).digest("hex").slice(0, 12)

/**  content hashes per archive: layouts and shared parts are hashed once  */
const digests = new WeakMap<JSZip, Map<string, Promise<string>>>()

/**  content hash of a part. XML is hashed in a canonical form -- parsed
     and re-serialized, so quoting, entity and empty-element spellings do
     not matter (a touched part is re-serialized) -- with relationship ids
     and layout ids blanked, since a copied slide carries them under other
     names, and slide-jump links left out (links to removed slides go)  */
const digest = async (zip: JSZip, part: string): Promise<string> => {
    let memo = digests.get(zip)
    if (memo === undefined) {
        memo = new Map()
        digests.set(zip, memo)
    }
    let hash = memo.get(part)
    if (hash === undefined) {
        hash = computeDigest(zip, part)
        memo.set(part, hash)
    }
    return await hash
}
const computeDigest = async (zip: JSZip, part: string, textless = false): Promise<string> => {
    const bytes = await bytesOf(zip, part)
    if (bytes === null)
        return "missing"
    let data: Buffer | string = bytes
    if (/\.(xml|rels)$/.test(part)) {
        let xml = decodeXml(bytes).replace(/^(<\?xml[^>]*\?>)?\s*/, "")
        try {
            const doc = parseXml(xml)

            /*  slide-jump links to removed slides are dropped by the engine  */
            for (const tag of [ "a:hlinkClick", "a:hlinkHover" ])
                for (const el of elements(doc, tag))
                    if ((el.getAttribute("action") ?? "").includes("hlinksldjump"))
                        el.parentNode?.removeChild(el)
            xml = serializeXml(doc)
        }
        catch {
            /*  malformed XML is hashed as is (verify.ts reports it)  */
        }
        data = xml
            .replace(/>\s+</g, "><")
            .replace(/\br:(id|embed|link|pict|dm|lo|qs|cs)="[^"]*"/g, "r:$1=\"\"")
            .replace(/\brelId="[^"]*"/g, "relId=\"\"")
            .replace(/(<p:sldLayoutId\b[^>]*?\bid=")\d+"/g, "$1\"")
        /*  a part whose text a text.replace changed: its runs (the text,
            and the runs a replacement emptied) left out  */
        if (textless)
            data = data.replace(/<a:r>[\s\S]*?<\/a:r>/g, "")
    }
    return createHash("sha1").update(data).digest("hex").slice(0, 12)
}

/**  type-tagged hashes of the parts a part relates to (charts one level
     deeper, so a swapped workbook or chart style is caught as well)  */
const relatedDigests = async (zip: JSZip, part: string, xml: string | null, depth: number,
    skip: string[] = [], repaired: string[] = [], released: string[] = [], data: string[] = [],
    inData = false, texts: string[] = []): Promise<string[]> => {
    const out: string[] = []
    const seen = new Set<string>(skip)
    for (const rel of await readRels(zip, part)) {
        const { el, id, kind, target } = rel

        /*  a duplicate id resolves to its first relationship (as repaired)  */
        if (relIs(rel, RELS.unprinted) || seen.has(id))
            continue
        seen.add(id)
        if (xml !== null && !xml.includes(`"${id}"`) && !relIs(rel, RELS.implicit))
            continue

        /*  a linked file (picture, OLE object, video) counts by its target  */
        if (target === null) {
            out.push(`${kind}:ext:${el.getAttribute("Target") ?? ""}`)
            continue
        }

        /*  a dead target carries no content that could be lost; a repaired
            one counts by its kind and its children  */
        if (zip.file(target) === null)
            continue
        /*  a chart whose data an op rewrote, and its workbook, count by kind  */
        const rewritten = data.includes(id) || (inData && kind === "package")
        const fixed = repaired.includes(target)
        let hash = rewritten ? "data" : fixed ? "repaired"
            : texts.includes(id) ? `text-${await computeDigest(zip, target, true)}` : await digest(zip, target)
        if (depth > 0)
            hash += `[${(await relatedDigests(zip, target, null, depth - 1, fixed ? released : [], repaired, [], [],
                data.includes(id))).join(",")}]`
        out.push(`${kind}:${hash}`)
    }
    return out.sort()
}

/**  all a:t text of the slide's notes part, null when it has none  */
const notesText = async (zip: JSZip, slidePart: string): Promise<string | null> => {
    const notes = (await readRels(zip, slidePart)).find((r) => r.kind === "notesSlide")?.target ?? null
    const xml = notes === null ? null : await canonText(zip, notes)
    return xml === null ? null
        : [ ...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g) ].map((t) => t[1]).join("\n")
}

/**  fingerprint of one slide: notes text and related-part hashes  */
const slidePrint = async (zip: JSZip, slidePart: string, skip: string[] = [],
    repaired: string[] = [], released: string[] = [], charts: string[] = [],
    texts: string[] = []): Promise<{ notes: string | null, assets: string[] }> => {
    const xml = await canonText(zip, slidePart) ?? ""
    return { notes: await notesText(zip, slidePart),
        assets: await relatedDigests(zip, slidePart, xml, 1, skip, repaired, released, charts, false, texts) }
}

/**  one connector of a slide: its name, its geometry (transform, preset
     or custom geometry with adjustments) and its glue (`st`/`end`, shape
     id, site)  */
interface ConnectorPrint {
    name: string
    geometry: string
    glue: { end: string, id: string, idx: string }[]
}

/**  the connectors of a slide by shape id -- only ids the slide gives
     one shape --, and the name of every shape id on it  */
const connectorPrints = (xml: string): { ids: Map<string, string>, connectors: Map<string, ConnectorPrint> } => {
    const connectors = new Map<string, ConnectorPrint>()
    const ids = new Map<string, string>()
    if (!xml.includes("cxnSp"))
        return { ids, connectors }
    let doc
    try {
        doc = parseXml(xml)
    }
    catch {
        return { ids, connectors }
    }
    const count = new Map<string, number>()
    for (const cNvPr of elements(doc, "p:cNvPr")) {
        const id = cNvPr.getAttribute("id") ?? ""
        if (!ids.has(id))
            ids.set(id, cNvPr.getAttribute("name") ?? "")
        count.set(id, (count.get(id) ?? 0) + 1)
    }
    for (const cxn of elements(doc, "p:cxnSp")) {
        const cNvPr = firstElement(cxn, "p:cNvPr")
        const id = cNvPr?.getAttribute("id") ?? ""
        if (count.get(id) !== 1)
            continue
        const spPr = childOf(cxn, [ "p:spPr" ])
        const geometry = [ "a:xfrm", "a:prstGeom", "a:custGeom" ].map((tag) => {
            const el = childOf(spPr, [ tag ])
            return el === null ? "" : serializeElement(el)
        }).join("|")
        const props = firstElement(cxn, "p:cNvCxnSpPr")
        const glue = [ "a:stCxn", "a:endCxn" ].flatMap((tag) => {
            const el = childOf(props, [ tag ])
            return el === null ? [] : [ { end: tag, id: el.getAttribute("id") ?? "", idx: el.getAttribute("idx") ?? "" } ]
        })
        connectors.set(id, { name: cNvPr?.getAttribute("name") ?? "", geometry, glue })
    }
    return { ids, connectors }
}

/**
 *  The connectors of a touched slide that changed although the plan did
 *  not ask for it: a connector keeps its geometry and glue unless an op
 *  routes it anew or gives it a frame (`SlideExpect.connectors`); it may
 *  only lose the glue to a shape that left the slide.
 *
 *  @param before - the source slide's XML
 *  @param after - the output slide's XML
 *  @param allowed - the shape ids of the connectors that may change
 *  @returns the names of the connectors that changed unasked
 */
const changedConnectors = (before: string, after: string, allowed: number[]): string[] => {
    const was = connectorPrints(before)
    if (was.connectors.size === 0)
        return []
    const now = connectorPrints(after)
    const changed: string[] = []
    const key = (g: ConnectorPrint["glue"][number]): string => `${g.end}:${g.id}:${g.idx}`
    for (const [ id, c ] of was.connectors) {
        const d = now.connectors.get(id)
        if (d === undefined || allowed.includes(Number(id)))
            continue
        const added = d.glue.filter((g) => !c.glue.some((o) => key(o) === key(g)))
        const dropped = c.glue.filter((g) => !d.glue.some((o) => key(o) === key(g)))
        /*  a glued shape still there (an id a new shape took names
            another one)  */
        if (d.geometry !== c.geometry || added.length > 0 || dropped.some((g) => now.ids.has(g.id) && now.ids.get(g.id) === was.ids.get(g.id)))
            changed.push(c.name)
    }
    return changed
}

/**
 *  The regroups of a touched slide that did not come out as planned:
 *  a formed group whose existing members do not lie in one group of its
 *  name, an ungrouped group still there, an element of it gone -- and
 *  the ones no op makes: a group of the source dissolved (gone while an
 *  element of it stays) that no op ungroups, a new group whose name no
 *  op forms (not checked when a repair renumbered shape ids).
 *
 *  @param before - the source slide's XML
 *  @param after - the output slide's XML
 *  @param regroups - the planned regroups
 *  @param renumbered - whether a repair may have renumbered shape ids
 *  @returns the findings
 */
const unlikeRegroups = (before: string, after: string, regroups: NonNullable<SlideExpect["regroups"]>, renumbered: boolean): string[] => {
    let doc
    let src
    try {
        doc = parseXml(after)
        src = parseXml(before)
    }
    catch {
        return []
    }
    const byId = new Map<string, Element>()
    for (const cNvPr of elements(doc, "p:cNvPr"))
        if (!byId.has(cNvPr.getAttribute("id") ?? ""))
            byId.set(cNvPr.getAttribute("id") ?? "", cNvPr.parentNode?.parentNode as Element)
    const findings: string[] = []
    const idOf = (el: Element): string => firstElement(el, "p:cNvPr")?.getAttribute("id") ?? ""
    const ungrouped = new Set(regroups.flatMap((r) => r.kind === "ungroup" ? [ String(r.id) ] : []))
    const sourceGroups = new Set(elements(src, "p:grpSp").map(idOf))
    for (const group of elements(src, "p:grpSp")) {
        const id = idOf(group)
        const kept = elements(group, "p:cNvPr").some((c) => c.parentNode?.parentNode !== group && byId.has(c.getAttribute("id") ?? ""))
        if (!ungrouped.has(id) && !byId.has(id) && kept)
            findings.push(`the group id ${id} would be dissolved although no op ungroups it`)
    }
    const formed = new Set(regroups.flatMap((r) => r.kind === "group" ? [ r.name ] : []))
    for (const group of renumbered ? [] : elements(doc, "p:grpSp")) {
        const name = firstElement(group, "p:cNvPr")?.getAttribute("name") ?? ""
        if (!sourceGroups.has(idOf(group)) && !formed.has(name))
            findings.push(`a group '${name}' would appear although no op forms it`)
    }
    for (const r of regroups) {
        const shapes = r.ids.map((id) => byId.get(String(id)))
        if (shapes.some((sh) => sh === undefined))
            findings.push(`an element ${r.kind === "group" ? `of group '${r.name}'` : `of ungrouped group id ${r.id}`} would be missing`)
        else if (r.kind === "group" && shapes.length > 0) {
            const parents = new Set(shapes.map((sh) => sh?.parentNode))
            const parent = [ ...parents ][0] as Element | undefined
            if (parents.size !== 1 || parent?.nodeName !== "p:grpSp"
                || firstElement(parent, "p:cNvPr")?.getAttribute("name") !== r.name)
                findings.push(`the elements of group '${r.name}' would not lie in that group`)
        }
        else if (r.kind === "ungroup" && byId.get(String(r.id))?.nodeName === "p:grpSp")
            findings.push(`the ungrouped group id ${r.id} would still be there`)
    }
    return findings
}

/**
 *  The ring helpers of a slide that did not come out as planned: a helper
 *  the plan adds is one top-level shape of its name, one it removes is
 *  gone.
 *
 *  @param after - the output slide's XML
 *  @param helpers - the planned helpers
 *  @returns the findings
 */
const unlikeHelpers = (after: string, helpers: NonNullable<SlideExpect["helpers"]>): string[] => {
    let doc
    try {
        doc = parseXml(after)
    }
    catch {
        return []
    }
    const tree = firstElement(doc, "p:spTree")
    const names = childrenOf(tree, [ "p:sp" ]).map((sp) => firstElement(sp, "p:cNvPr")?.getAttribute("name") ?? "")
    return helpers.flatMap(({ name, present }) => {
        const count = names.filter((n) => n === name).length
        return count === (present ? 1 : 0) ? []
            : [ `the arrival-ring helper '${name}' would ${present ? count === 0 ? "be missing" : "be there twice" : "stay"}` ]
    })
}

/**  one animation effect of a slide as the timing guard compares it: its
     sequence (`main`, or the trigger's shape id), its XML (the effect
     node type left out: a click group that lost its click effect starts
     with the next one), its target shape ids and their parts  */
interface EffectPrint {
    seq: string
    xml: string
    targets: string[]
    parts: EffectTarget[]
}

/**  the effects of a slide in sequence order, its build entries and its
     shape ids; null when its timing does not parse  */
const timingPrint = (xml: string): { effects: EffectPrint[], builds: Map<string, string>, ids: Set<string> } | null => {
    let doc
    try {
        doc = parseXml(xml)
    }
    catch {
        return null
    }
    const effects: EffectPrint[] = []
    const builds = new Map<string, string>()
    const timing = timingOf(doc)
    for (const { cTn, trigger } of timing === null ? [] : sequences(timing))
        for (const par of elements(cTn, "p:par").filter(isEffectPar)) {
            const copy = par.cloneNode(true) as Element
            childOf(copy, [ "p:cTn" ])?.removeAttribute("nodeType")
            effects.push({ seq: trigger ?? "main", xml: serializeElement(copy),
                targets: elements(par, "p:spTgt").map((t) => t.getAttribute("spid") ?? ""), parts: elements(par, "p:spTgt").map(targetOf) })
        }
    for (const bld of childrenOf(childOf(timing, [ "p:bldLst" ])))
        builds.set(`${bld.getAttribute("spid") ?? ""}|${bld.getAttribute("grpId") ?? ""}`, serializeElement(bld))
    return { effects, builds, ids: new Set(elements(doc, "p:cNvPr").map((c) => c.getAttribute("id") ?? "")) }
}

/**
 *  The animation changes of a touched slide the plan did not ask for:
 *  every effect of the source stays -- its XML, its sequence, its order
 *  among the effects that stay, its build entry -- unless its target or
 *  trigger shape left the slide or an op removes it (`SlideExpect.timing`
 *  clears); a slide no animation op touches gains no effect.
 *
 *  @param before - the source slide's XML
 *  @param after - the output slide's XML
 *  @param timing - what the plan does to the slide's animations
 *  @returns the findings, empty when the animations changed as planned
 */
export const changedTiming = (before: string, after: string, timing: SlideExpect["timing"]): string[] => {
    if (!before.includes("<p:timing") && !after.includes("<p:timing"))
        return []
    const was = timingPrint(before)
    const now = timingPrint(after)
    if (was === null || now === null)
        return []
    const findings: string[] = []
    /*  an effect's position among the effects of its sequence whose
        first target is a shape  */
    const nthOf = (e: EffectPrint, spid: string): number => was.effects.filter((x) => x.seq === e.seq && x.targets[0] === spid).indexOf(e)
    const cleared = (e: EffectPrint): boolean => (timing?.clears ?? []).some((c) =>
        (c.seq === null || String(c.seq) === e.seq) && (c.target === null || e.targets.includes(String(c.target)))
        && (c.beyond === undefined || e.parts.some((t) => t.spid === String(c.target) && partBeyond(t.part, c.beyond as PartCounts)))
        && (c.nth === undefined || c.nth.includes(nthOf(e, String(c.target)))))
    const stays = (e: EffectPrint): boolean => e.targets.every((id) => now.ids.has(id)) && (e.seq === "main" || now.ids.has(e.seq))
        && !cleared(e)
    const kept = was.effects.filter(stays)

    /*  each effect that stays, in its sequence, in order  */
    for (const seq of [ ...new Set(kept.map((e) => e.seq)) ]) {
        const want = kept.filter((e) => e.seq === seq).map((e) => e.xml)
        let at = 0
        for (const e of now.effects.filter((n) => n.seq === seq))
            if (at < want.length && e.xml === want[at])
                at++
        if (at < want.length)
            findings.push(`an animation effect of the ${seq === "main" ? "main sequence" : `trigger of shape id ${seq}`} would change or go `
                + "although no op removed it")
    }
    /*  no effect appears without an op adding effects  */
    if (timing === undefined || !timing.adds) {
        const before = was.effects.map((e) => `${e.seq}|${e.xml}`)
        if (now.effects.some((e) => !before.includes(`${e.seq}|${e.xml}`)))
            findings.push("an animation effect would appear or change although no op animates the slide")
    }
    /*  the build entries of the effects that stay  */
    for (const e of kept)
        for (const [ key, xml ] of was.builds)
            if (e.xml.includes(`grpId="${key.split("|")[1] ?? ""}"`) && e.targets.includes(key.split("|")[0] ?? "")
                && now.builds.get(key) !== xml) {
                findings.push(`the build entry of shape id ${key.split("|")[0] ?? ""} would change although no op removed its effects`)
                break
            }
    return [ ...new Set(findings) ]
}

/**  the transition of a slide's XML as text ("" for none, null when the
     XML does not parse)  */
const transitionPrint = (xml: string): string | null => {
    if (!xml.includes("transition>") && !xml.includes("<p:transition"))
        return ""
    try {
        const node = transitionNode(parseXml(xml))
        return node === null ? "" : serializeElement(node)
    }
    catch {
        return null
    }
}

/**
 *  Whether a slide's transition changed: the `p:transition` -- or the
 *  `mc:AlternateContent` holding it -- of the source slide and of the
 *  output slide differ.
 *
 *  @param before - the source slide's XML
 *  @param after - the output slide's XML
 *  @returns true when the transition changed
 */
export const changedTransition = (before: string, after: string): boolean => {
    const was = transitionPrint(before)
    const now = transitionPrint(after)
    return was !== null && now !== null && was !== now
}

/**  the pictures of an output slide that do not show the image an op put
     in -- missing, or showing another image  */
const unshownPictures = async (zip: JSZip, part: string, xml: string, pictures: PictureShown[]): Promise<string[]> => {
    if (pictures.length === 0)
        return []
    const doc = parseXml(xml)
    const rels = await readRels(zip, part)
    const findings: string[] = []
    for (const { id, image } of pictures) {
        const pic = elements(doc, "p:pic").find((p) => firstElement(p, "p:cNvPr")?.getAttribute("id") === id) ?? null
        const embed = (pic === null ? null : firstElement(pic, "a:blip"))?.getAttributeNS(NS_R, "embed") ?? ""
        const target = rels.find((r) => r.id === embed)?.target ?? null
        const shown = target === null ? null : await digest(zip, target)
        if (shown !== image)
            findings.push(`the picture (id ${id}) ${pic === null ? "is missing" : "does not show the image an op put in"} (${image})`)
    }
    return findings
}

/**  slide part paths in presentation order  */
const slideParts = async (zip: JSZip): Promise<string[]> => {
    const pres = await canonText(zip, "ppt/presentation.xml")
    return pres === null ? []
        : slideList(zip, parseXml(pres), await readRels(zip, "ppt/presentation.xml")).map((s) => s.part ?? "")
}

/**  remove the entries of `b` from `a` (multiset difference)  */
const minus = (a: string[], b: string[]): string[] => {
    const rest = [ ...a ]
    for (const x of b) {
        const i = rest.indexOf(x)
        if (i >= 0)
            rest.splice(i, 1)
    }
    return rest
}

/**  split a related-part entry `type:hash[child,...]` into its parts  */
const parseEntry = (entry: string): { base: string, children: string[] } => {
    const i = entry.indexOf("[")
    return { base: entry.slice(0, i), children: entry.slice(i + 1, -1).split(",").filter((c) => c !== "") }
}

/**  the drawing shapes of a slide's SmartArt graphics whose text is not
     their node's (`unlikeShapes`), by data part  */
const unlikeOf = async (zip: JSZip, slidePart: string, ids: string[]): Promise<Map<string, string[]>> => {
    const rels = await readRels(zip, slidePart)
    const out = new Map<string, string[]>()
    for (const rel of rels.filter((r) => ids.includes(r.id) && r.kind === "diagramData" && r.target !== null)) {
        const data = await canonText(zip, rel.target as string)
        const dataDoc = data === null ? null : parseXml(data)
        const relId = dataDoc === null ? null : firstElement(dataDoc, "dsp:dataModelExt")?.getAttribute("relId") ?? null
        const drawingPart = rels.find((r) => r.id === relId)?.target ?? null
        const drawing = drawingPart === null ? null : await canonText(zip, drawingPart)
        if (dataDoc !== null && drawing !== null)
            out.set(rel.id, unlikeShapes(dataDoc, parseXml(drawing)))
    }
    return out
}

/**
 *  The SmartArt graphics whose drawing a text.replace left out of step
 *  with their node texts: a drawing shape that showed its node's text
 *  before must still show it.
 *
 *  @param before - the input deck
 *  @param source - the source slide part
 *  @param after - the output deck
 *  @param part - the output slide part
 *  @param ids - the relationship ids of the SmartArt parts that changed
 *  @returns the findings
 */
const unlikeSmartArt = async (before: JSZip, source: string, after: JSZip, part: string, ids: string[]): Promise<string[]> => {
    if (ids.length === 0)
        return []
    const was = await unlikeOf(before, source, ids)
    const findings: string[] = []
    for (const [ id, now ] of await unlikeOf(after, part, ids))
        for (const shape of now.filter((s) => !(was.get(id) ?? []).includes(s)))
            findings.push(`the SmartArt drawing shape ${shape} would no longer show its node's text`)
    return findings
}

/**  the comment part of a slide parsed, null without one (undefined when
     it does not parse)  */
const commentDoc = async (zip: JSZip, slidePart: string): Promise<Document | null | undefined> => {
    const rel = (await readRels(zip, slidePart)).find((r) => r.el.getAttribute("Type") === REL_COMMENTS)
    const xml = rel === undefined || rel.target === null ? null : await canonText(zip, rel.target)
    if (xml === null)
        return null
    try {
        return parseXml(xml)
    }
    catch {
        return undefined
    }
}

/**  the ids of the modern review comments and replies of a slide by
     their places, `comment <n>` and `reply <n>.<m>`  */
const commentPlaces = async (zip: JSZip, slidePart: string): Promise<Map<string, string>> => {
    const doc = await commentDoc(zip, slidePart)
    const out = new Map<string, string>()
    for (const [ n, cm ] of (doc === null || doc === undefined ? [] : elements(doc, "p188:cm")).entries()) {
        out.set(`comment ${n}`, cm.getAttribute("id") ?? "")
        for (const [ m, reply ] of elements(cm, "p188:reply").entries())
            out.set(`reply ${n}.${m}`, reply.getAttribute("id") ?? "")
    }
    return out
}

/**  the modern review comments of a slide by id: a comment's XML
     without its replies and slide monikers, a reply's XML; null without
     a comment part. A slide copy's comments are its own (fresh ids, a
     reply's link to its comment along): by their places, `comment <n>`
     and `reply <n>.<m>`, every attribute naming an id of the part left
     out -- or one of the `free` ids only (those a repair renewed).  */
const commentPrints = async (zip: JSZip, slidePart: string, byPlace = false, free: Set<string> | null = null):
    Promise<Map<string, string> | null> => {
    const doc = await commentDoc(zip, slidePart)
    if (doc === null)
        return null
    const out = new Map<string, string>()
    if (doc === undefined)
        return out
    /*  the slide monikers name the slide (a copy's its own)  */
    for (const monikers of elements(doc, "pc:sldMkLst"))
        monikers.parentNode?.removeChild(monikers)
    const ids = free ?? new Set([ ...elements(doc, "p188:cm"), ...elements(doc, "p188:reply") ].map((c) => c.getAttribute("id") ?? ""))
    const print = (el: Element): string => {
        if (byPlace)
            for (const node of [ el, ...elements(el, "*") ])
                for (const attr of Array.from(node.attributes).filter((a) => ids.has(a.value)))
                    node.removeAttribute(attr.name)
        return serializeElement(el)
    }
    for (const [ n, cm ] of elements(doc, "p188:cm").entries()) {
        for (const [ m, reply ] of elements(cm, "p188:reply").entries())
            out.set(`reply ${byPlace ? `${n}.${m}` : reply.getAttribute("id") ?? ""}`, print(reply.cloneNode(true) as Element))
        const own = cm.cloneNode(true) as Element
        for (const list of childrenOf(own, [ "p188:replyLst" ]))
            own.removeChild(list)
        out.set(`comment ${byPlace ? String(n) : cm.getAttribute("id") ?? ""}`, print(own))
    }
    return out
}

/**
 *  The review comments of a touched slide that changed other than the
 *  plan says: every comment and reply of the source keeps its XML (a
 *  comment may gain replies; a copy's in its place, with ids of its
 *  own; those a repair gave fresh GUIDs in their places, with ids of
 *  their own, every other id kept), exactly the planned number of
 *  comments and replies comes.
 *
 *  @param before - the input deck
 *  @param source - the source slide part
 *  @param after - the output deck
 *  @param part - the output slide part
 *  @param added - the comments and replies the plan adds
 *  @param renewed - the GUIDs a repair renewed of the slide's comments
 *  @returns the findings
 */
const changedComments = async (before: JSZip, source: string, after: JSZip, part: string, added: number,
    renewed: string[] | undefined): Promise<string[]> => {
    const copy = part !== source
    let free: [ Set<string>, Set<string> ] | [ null, null ] = [ null, null ]
    if (!copy && renewed !== undefined) {
        /*  the renewed ids and the fresh ones in their places  */
        const old = new Set(renewed)
        const places = await commentPlaces(after, part)
        free = [ old, new Set([ ...await commentPlaces(before, source) ].flatMap(([ place, id ]) =>
            old.has(id) && places.has(place) ? [ places.get(place) as string ] : [])) ]
    }
    const byPlace = copy || renewed !== undefined
    const was = await commentPrints(before, source, byPlace, free[0]) ?? new Map<string, string>()
    const now = await commentPrints(after, part, byPlace, free[1]) ?? new Map<string, string>()
    const findings: string[] = []
    for (const [ id, xml ] of was)
        if (now.get(id) !== xml)
            findings.push(`the ${id.split(" ")[0] ?? ""} ${id.split(" ")[1] ?? ""} would change or go although no op touched it`)
    const come = [ ...now.keys() ].filter((id) => !was.has(id)).length
    if (come !== added)
        findings.push(`${come} review comment(s) or replies would come, the ops add ${added}`)
    return findings
}

/**  outcome of the content comparison: `blocked` findings mean another
     slide's content would appear (an overwrite or swap); `lost` items are
     content that would vanish. Both fail the apply.  */
export interface ContentCheck {
    blocked: string[]
    lost: { slide: number, what: string }[]
}

/**
 *  Compare the content of an apply's output against its input.
 *
 *  @param before - the input deck
 *  @param after - the output deck
 *  @param expects - one expectation per output slide, in output order
 *  @param repaired - package parts the engine repaired (W_REPAIRED), among
 *                    them layouts, masters and themes
 *                    exempt from the layout check
 *  @returns blocking findings and mere losses; both empty when nothing
 *           changed that the plan kept
 */
export const verifyContent = async (before: JSZip, after: JSZip, expects: SlideExpect[],
    repaired: Set<string> = new Set()): Promise<ContentCheck> => {
    const blocked: string[] = []
    const lost: { slide: number, what: string }[] = []
    const outParts = await slideParts(after)
    for (const [ i, exp ] of expects.entries()) {
        const outPart = outParts[i]
        /*  the ring helpers: also on a new slide  */
        if (outPart !== undefined && exp.helpers !== undefined)
            for (const finding of unlikeHelpers(await canonText(after, outPart) ?? "", exp.helpers))
                blocked.push(`slide ${exp.label}: ${finding}`)
        if (exp.source === null || outPart === undefined)
            continue
        const was = await slidePrint(before, exp.source, exp.released, exp.repaired?.before, exp.repaired?.released, exp.charts,
            exp.diagrams)
        const now = await slidePrint(after, outPart, [], exp.repaired?.after, exp.repaired?.released, exp.charts, exp.diagrams)
        for (const finding of await unlikeSmartArt(before, exp.source, after, outPart, exp.diagrams ?? []))
            blocked.push(`slide ${exp.label}: ${finding}`)
        if (!exp.notes && was.notes !== now.notes) {
            if (now.notes === null || now.notes === "")
                lost.push({ slide: i, what: "speaker notes" })
            else
                blocked.push(`slide ${exp.label}: speaker notes would change although no op set them`)
        }
        const sourceXml = await canonText(before, exp.source) ?? ""
        const outXml = await canonText(after, outPart) ?? ""
        for (const finding of unlikeRegroups(sourceXml, outXml, exp.regroups ?? [], exp.timingRepaired === true))
            blocked.push(`slide ${exp.label}: ${finding}`)
        for (const name of changedConnectors(sourceXml, outXml, exp.connectors ?? []))
            blocked.push(`slide ${exp.label}: connector '${name}' would change although no op moved it or an element it is glued to`)
        for (const finding of exp.timingRepaired === true ? [] : changedTiming(sourceXml, outXml, exp.timing))
            blocked.push(`slide ${exp.label}: ${finding}`)
        if (exp.transition !== true && changedTransition(sourceXml, outXml))
            blocked.push(`slide ${exp.label}: the slide transition would change although no op set it`)
        for (const finding of await unshownPictures(after, outPart, outXml, exp.pictures ?? []))
            blocked.push(`slide ${exp.label}: ${finding}`)

        /*  comments an op adds: checked one by one, not by the part's hash  */
        if (exp.comments !== undefined) {
            for (const finding of await changedComments(before, exp.source, after, outPart, exp.comments, exp.commentsRenewed))
                blocked.push(`slide ${exp.label}: ${finding}`)
            was.assets = was.assets.filter((a) => !a.startsWith("comments:"))
            now.assets = now.assets.filter((a) => !a.startsWith("comments:"))
        }
        if (exp.assets === "any")
            continue

        /*  parts that vanished are a loss; a part that appeared or changed
            is foreign content -- unless it is a vanished part that only
            lost some of its own children (e.g. a picture inside SmartArt).
            Replaced images count as a multiset: the new ones (`to`) join
            what the slide had and must come, the old ones (`from`) may go
            -- so an image moved between pictures or two exchanged images
            are checked in any op order  */
        const image = (hash: string): string => `image:${hash}[]`
        const replaced = exp.replaced ?? []
        const comes = replaced.flatMap((swap) => swap.to === null ? [] : [ image(swap.to) ])
        const expected = [ ...was.assets, ...comes ]
        const added = minus(now.assets, expected)
        let gone = minus(expected, now.assets)
        gone = minus(gone, replaced.flatMap((swap) => swap.from.map(image)))
        for (const entry of minus(comes, minus(comes, gone))) {
            blocked.push(`slide ${exp.label}: the image an op put in place (${entry.slice(6, -2)}) is missing`)
            gone.splice(gone.indexOf(entry), 1)
        }

        /*  "grow": the planned elements account for their images (by
            content), SVG fallbacks and charts; anything beyond is foreign  */
        if (exp.assets === "grow" && exp.grow !== undefined) {
            const images = [ ...exp.grow.images ]
            let fallbacks = exp.grow.fallbacks
            let charts = exp.grow.charts
            for (let j = added.length - 1; j >= 0; j--) {
                const entry = added[j] as string
                const planned = images.indexOf(entry.replace(/^image:([0-9a-f]+)\[\]$/, "$1"))
                if (entry.startsWith("image:") && planned >= 0)
                    images.splice(planned, 1)
                else if (entry.startsWith("image:") && fallbacks > 0)
                    fallbacks--
                else if (entry.startsWith("chart:") && charts > 0)
                    charts--
                else
                    continue
                added.splice(j, 1)
            }
        }
        for (const entry of added) {
            const a = parseEntry(entry)
            const k = gone.findIndex((g) => parseEntry(g).base === a.base
                && minus(a.children, parseEntry(g).children).length === 0)
            if (k < 0) {
                blocked.push(`slide ${exp.label}: images, charts or embedded objects would change `
                    + `although no op touched them (${was.assets.join(" ")} -> ${now.assets.join(" ")})`)
                break
            }
            const g = parseEntry(gone[k] as string)
            for (const child of minus(g.children, a.children))
                lost.push({ slide: i, what: `${child.slice(0, child.indexOf(":"))} inside ${a.base.slice(0, a.base.indexOf(":"))}` })
            gone.splice(k, 1)
        }
        for (const entry of gone) {
            const type = entry.slice(0, entry.indexOf(":"))
            if (!(exp.textReplaced === true && type === "image"))
                lost.push({ slide: i, what: type })
        }
    }

    /*  layouts, masters and themes are never changed by an apply  */
    for (const part of Object.keys(before.files).filter((f) =>
        /^ppt\/(slideLayouts|slideMasters|theme)\/[^/]+\.xml$/.test(f) && after.file(f) !== null && !repaired.has(f))) {
        const xmlBefore = await canonText(before, part) ?? ""
        const xmlAfter = await canonText(after, part) ?? ""
        const was = `${await digest(before, part)} ${(await relatedDigests(before, part, xmlBefore, 1)).join(" ")}`
        const now = `${await digest(after, part)} ${(await relatedDigests(after, part, xmlAfter, 1)).join(" ")}`
        if (was !== now)
            blocked.push(`${part}: layout/master content would change`)
    }
    return { blocked, lost }
}

/**
 *  The byte guard: every part of an untouched slide keeps its exact bytes
 *  (it is never written at all).
 *
 *  @param zip - the edited package
 *  @param untouched - the parts of untouched slides with their input entry
 *  @param after - the output deck
 *  @returns findings, empty when every such part is unchanged
 */
export const byteGuard = async (zip: JSZip, untouched: Map<string, JSZip.JSZipObject | null>, after: JSZip): Promise<string[]> => {
    const changed: string[] = []
    for (const [ name, file ] of untouched) {
        const now = await bytesOf(after, name)
        if (zip.file(name) !== file || file === null || now === null || !now.equals(await bytesOf(zip, name) as Buffer))
            changed.push(`${name}: part of an untouched slide would change`)
    }
    return changed
}
