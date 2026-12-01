/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: seeded random apply sequences checked against an expected
**  model after EVERY apply -- not only "the file is intact", but every
**  slide still has its own title, notes, image, chart, embedded OLE object,
**  section and sldId, and its textboxes, table and chart carry what el.set
**  (text, frame, fill, transparency, alt text, image, table cells,
**  rows and columns, chart data) and
**  text.replace made of them, its textboxes stack as el.add and el.set
**  `zOrder` (front, back) placed them, also across layout changes
**  (slide.fill `layout`); slide links jump to their target after moves and copies
**  and are gone once the target is removed; section starts, renames and
**  removals give the expected section of every slide; on a slide with a
**  crafted diagram (groups, connectors glued as PowerPoint glues them)
**  el.set frame of an end, of a group or of a group's child, el.set rename
**  and text by path and el.add glued connectors keep every glued
**  connector's ends on the sites it is glued to, and the names and texts
**  as the ops left them; the animations of every slide (anim.add on the
**  main sequence and on triggers, anim.set replace, anim.clear, el.rm of
**  animated and triggering textboxes, slide copies, renames by path;
**  anim.explain in place of the main sequence, its notes paragraph; the
**  effect on a paragraph a text change then removes) and
**  the transitions (the `transition` field set, replaced and removed;
**  slide.morph copies with their changes, animations dropped, the Morph
**  transition; copies keeping their source's), rich speaker notes (set,
**  replaced in, continued by anim.explain, copied) and the character and
**  paragraph formats and columns of textboxes (kept under a new text),
**  shapes grouped (new ones, a loose one joining, one turned), their
**  group moved and ungrouped, later ops of the same document on the
**  regrouped shapes (a member moved by its path, the group ungrouped
**  again, ungrouped children moved and grouped anew; every frame on the
**  slide as the ops left it), review comments and replies (copied with their slide) read back
**  by `state` as the model expects them. Runs on a copy of
**  the fixture serialized like PowerPoint does (CRLF after the XML
**  declaration), and on the private corporate templates if present. A long run is configured by
**  PPTC_FUZZ_ROUNDS (rounds per seed) and PPTC_FUZZ_SEEDS (comma-separated
**  seeds), e.g. `PPTC_FUZZ_ROUNDS=150 PPTC_FUZZ_SEEDS=1,2,3 npx vitest run
**  test/integration/fuzz-semantic.test.ts`.
*/

import { describe, expect, it } from "vitest"
import { existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import JSZip from "jszip"
import { buildEmptyDeck } from "../../src/engine/seed.js"
import { DeckArchive, readDeckState, readTemplateInfo } from "../../src/engine/reader.js"
import { expectIntact } from "../util/integrity.js"
import { executeOps, type ExecuteOptions } from "../../src/commands/apply.js"
import type { CommentInfo, ShapeInfo, SlideAnimations } from "../../src/core/model.js"
import type { AnimTarget } from "../../src/schema/payloads.js"
import { connectorEnds, toSlide } from "../../src/core/geometry.js"
import { chainOf, xfrmOf } from "../../src/engine/xfrm.js"
import { elements, firstElement, parseXml } from "../../src/engine/xml.js"
import { craftDiagram } from "../util/crafted.js"

const here = path.dirname(fileURLToPath(import.meta.url))
const FIXTURE = path.join(here, "..", "fixtures", "neutral-template.pptx")
const PRIVATE = path.join(here, "..", "..", "private-templates")
const TMP = path.join(here, "..", "tmp")

/**  long-run configuration (defaults: the regular test run)  */
const ROUNDS = process.env["PPTC_FUZZ_ROUNDS"] === undefined ? null : Number(process.env["PPTC_FUZZ_ROUNDS"])
const SEEDS = process.env["PPTC_FUZZ_SEEDS"] === undefined ? null
    : process.env["PPTC_FUZZ_SEEDS"].split(",").map((x) => Number(x.trim()))
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

/**  smallest valid 1x1 PNG; a trailing tag after IEND makes each image distinct  */
const PIXEL = Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
    "base64")

/**  deterministic PRNG (mulberry32)  */
const prng = (seed: number): (() => number) => () => {
    seed = (seed + 0x6D2B79F5) | 0
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
}

/**  the fixture re-serialized like PowerPoint: CRLF after every XML declaration  */
const powerPointStyled = async (file: string): Promise<string> => {
    mkdirSync(TMP, { recursive: true })
    const zip = await JSZip.loadAsync(readFileSync(file))
    for (const name of Object.keys(zip.files).filter((f) => /\.(xml|rels)$/.test(f)))
        zip.file(name, (await (zip.file(name) as JSZip.JSZipObject).async("string"))
            .replace(/^(<\?xml[^>]*\?>)\n?/, "$1\r\n"))
    const out = path.join(TMP, "fuzz-semantic-template.pptx")
    writeFileSync(out, await zip.generateAsync({ type: "nodebuffer" }))
    return out
}

/**  expected content of one slide; `boxes` maps a textbox name to
     "text|x|fill|altText|transparency" and the table to its cells,
     `stack` lists the textboxes back to front; `titled` whether its
     layout has a title placeholder (a fill can retitle it)  */
interface Expected { title: string, notes: string, image: string | null, chart: string | null, ole: string | null, id: number | null,
    section: string | null, boxes: Record<string, string>, stack: string[], links: Record<string, string | null>, titled: boolean,
    diagram: Diagram | null, anims: Anims, transition: unknown, notesRich: unknown[] | null, fmt: Record<string, string>,
    gx: Record<string, string>, comments: string[] }

/**  the element an animation names in the fuzz model: a textbox by name,
     the picture, the chart, a diagram element by its role  */
type AnimRef = { box: string, para?: true } | { image: true } | { chart: true } | { role: number }

/**  the expected animations of a slide: the main sequence and the
     triggers (by the element clicked), each effect as `type:effect` with
     its target  */
interface Anims { main: { fx: string, target: AnimRef }[], triggers: { click: AnimRef, steps: { fx: string, target: AnimRef }[] }[] }

/**  what one slide actually shows; `glueOff` lists the glued connector
     ends that do not lie on their site  */
interface Actual { title: string, notes: string | null, id: number, image: string | null, chart: string | null, ole: string | null, section: string | null,
    boxes: Record<string, string>, stack: string[], links: Record<string, string | null>, diagram: Diagram | null, glueOff: string[],
    anims: string[], transition: unknown, notesRich: unknown[] | null, fmt: Record<string, string>, gx: Record<string, string>,
    comments: string[] }

/**  the name of an animation target as the fuzz compares it: generated
     suffixes cut, a path joined by "/", a paragraph as `#p<n>`  */
const animName = (target: AnimTarget): string => {
    const el = typeof target === "string" || Array.isArray(target) ? target : target.el
    const name = (Array.isArray(el) ? el.join("/") : el).replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/, "")
    return typeof target === "object" && !Array.isArray(target) && "paragraph" in target ? `${name}#p${String(target.paragraph)}` : name
}

/**  the animations of a slide as `state` reads them: one line per effect,
     its sequence first  */
const animsOf = (animations: SlideAnimations | undefined): string[] => animations === undefined ? [] : [
    ...animations.main.map((st) => `main ${st.type}:${st.effect}:${animName(st.target)}`),
    ...animations.triggers.flatMap((t) => t.steps.map((st) => `${animName(t.click)} ${st.type}:${st.effect}:${animName(st.target)}`)) ]

/**  the expected animation lines of a slide (the element names as the
     model has them now)  */
const expectedAnims = (m: Expected): string[] => {
    const name = (ref: AnimRef): string => "box" in ref ? `${ref.box}${ref.para === true ? "#p0" : ""}` : "image" in ref ? "Bild"
        : "chart" in ref ? "Diagramm" : ref.role < 10 ? `Gruppe/${m.diagram?.names[ref.role] ?? "?"}` : m.diagram?.names[ref.role] ?? "?"
    return [ ...m.anims.main.map((a) => `main ${a.fx}:${name(a.target)}`),
        ...m.anims.triggers.flatMap((t) => t.steps.map((a) => `${name(t.click)} ${a.fx}:${name(a.target)}`)) ]
}

/**  the diagram of a slide: the names and texts of its elements by their
     shape id offset (the group's id is DIAGRAM)  */
interface Diagram { names: Record<number, string>, texts: Record<number, string> }

/**  the shape id of the crafted diagram's group  */
const DIAGRAM = 1900

/**  the diagram elements the fuzz changes, by id offset: Kind A, Kind B,
     Box, Kreis  */
const ROLES = [ 1, 2, 10, 11 ]

/**  the shapes of a slide, the groups' children after each group  */
const flat = (shapes: ShapeInfo[]): ShapeInfo[] => shapes.flatMap((sh) => [ sh, ...flat(sh.children ?? []) ])

/**  the diagram of a slide as read, null without one  */
const diagramOf = (shapes: ShapeInfo[]): Diagram | null => {
    const all = flat(shapes)
    if (!all.some((sh) => sh.id === DIAGRAM + 10))
        return null
    const names: Record<number, string> = {}
    const texts: Record<number, string> = {}
    for (const role of ROLES) {
        const sh = all.find((x) => x.id === DIAGRAM + role)
        names[role] = sh?.name ?? "?"
        texts[role] = sh?.text ?? ""
    }
    return { names, texts }
}

/**  the middle of a side of a frame (the site of a rectangle's or an
     ellipse's side)  */
const sidePoint = (f: { x: number, y: number, w: number, h: number }, side: string): { x: number, y: number } => ({
    x: side === "left" ? f.x : side === "right" ? f.x + f.w : f.x + f.w / 2,
    y: side === "top" ? f.y : side === "bottom" ? f.y + f.h : f.y + f.h / 2
})

/**  the glued connector ends of a slide that do not lie on their glued
     site (a side's: the middle of that edge of the element's frame)  */
const glueOff = (shapes: ShapeInfo[], doc: ReturnType<typeof parseXml>): string[] => {
    const all = flat(shapes)
    const off: string[] = []
    for (const cxn of elements(doc, "p:cxnSp")) {
        const id = Number(firstElement(cxn, "p:cNvPr")?.getAttribute("id") ?? "0")
        const info = all.find((sh) => sh.id === id)
        const xf = xfrmOf(cxn)
        if (info === undefined || xf === null)
            continue
        const ends = connectorEnds(xf)
        const points = [ ends.from, ends.to ].map((p) => toSlide(chainOf(cxn), p)).map((p) => ({ x: p.x / 914400, y: p.y / 914400 }))
        for (const [ i, glue ] of [ info.from, info.to ].entries()) {
            if (glue === undefined || glue.side === undefined)
                continue
            const f = all.find((sh) => JSON.stringify(sh.path ?? sh.name) === JSON.stringify(glue.el))?.frame ?? null
            const want = f === null ? null : sidePoint(f, glue.side)
            const p = points[i] as { x: number, y: number }
            if (want === null || Math.abs(want.x - p.x) > 0.011 || Math.abs(want.y - p.y) > 0.011)
                off.push(`${info.name}.${i === 0 ? "from" : "to"}`)
        }
    }
    return off
}

/**  the textboxes and the table of a slide as the fuzz model sees them  */
const boxesOf = (shapes: ShapeInfo[]): Record<string, string> => {
    const out: Record<string, string> = {}
    for (const sh of shapes) {
        const name = /^((?:Box|Tab)\d*)-[0-9a-f-]{36}$/.exec(sh.name)?.[1]
        if (name !== undefined)
            out[name] = name.startsWith("Tab") ? JSON.stringify(sh.table)
                : [ sh.text ?? "", sh.frame?.x ?? "", sh.fill ?? "", sh.altText ?? "", sh.transparency ?? "" ].join("|")
    }
    return out
}

/**  the character and paragraph formats and the columns of the
     textboxes of a slide that carry some: columns, then charSpacing,
     caps, indent, firstLine and tabs of the first run and paragraph  */
const fmtOf = (shapes: ShapeInfo[]): Record<string, string> => {
    const out: Record<string, string> = {}
    for (const sh of shapes) {
        const name = /^(Box\d+)-[0-9a-f-]{36}$/.exec(sh.name)?.[1]
        const p = sh.paragraphs?.[0]
        const r = p?.runs[0]
        const facts = [ sh.columns ?? 1, r?.charSpacing ?? null, r?.caps ?? null, p?.indent ?? null, p?.firstLine ?? null, p?.tabs ?? null ]
        if (name !== undefined && facts.some((f, i) => i === 0 ? f !== 1 : f !== null))
            out[name] = JSON.stringify(facts)
    }
    return out
}

/**  the shapes el.group and el.ungroup of the fuzz work on (`Gx<n>a`,
     `Gx<n>b`): their frame on the slide, rotation and the top-level
     group they lie in  */
const gxOf = (shapes: ShapeInfo[]): Record<string, string> => {
    const out: Record<string, string> = {}
    for (const sh of flat(shapes)) {
        const name = /^(Gx\d+[ab])-[0-9a-f-]{36}$/.exec(sh.name)?.[1]
        if (name !== undefined)
            out[name] = [ sh.frame?.x, sh.frame?.y, sh.frame?.w, sh.frame?.h, sh.rotation ?? 0,
                (sh.path?.length ?? 0) > 1 ? sh.path?.[0] : "" ].join("|")
    }
    return out
}

/**  the review comments of a slide: `author: text`, each reply after
     ` > `  */
const commentsOf = (comments: CommentInfo[] | undefined): string[] =>
    (comments ?? []).map((c) => `${c.author}: ${c.text}${(c.replies ?? []).map((r) => ` > ${r.author}: ${r.text}`).join("")}`)

/**  the textboxes of a slide back to front  */
const stackOf = (shapes: ShapeInfo[]): string[] =>
    shapes.flatMap((sh) => /^(Box\d+)-[0-9a-f-]{36}$/.exec(sh.name)?.[1] ?? [])

/**  the section names of the deck in order, as the file lists them  */
const sectionNames = async (deck: string): Promise<string[]> => {
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const pres = await (zip.file("ppt/presentation.xml") as JSZip.JSZipObject).async("string")
    return [ ...pres.matchAll(/<p14:section name="([^"]*)"/g) ].map((m) => m[1] as string)
}

/**  the link elements of a slide (`Link<n>`) with the title of the slide
     their run or shape link jumps to, null when the link is gone  */
const linksOf = (shapes: ShapeInfo[], titles: Map<number, string>): Record<string, string | null> => {
    const out: Record<string, string | null> = {}
    for (const sh of shapes) {
        const name = /^(Link\d+)-[0-9a-f-]{36}$/.exec(sh.name)?.[1]
        const link = sh.hyperlink ?? sh.paragraphs?.[0]?.runs[0]?.hyperlink
        const id = /^slide:id:(\d+)$/.exec(link ?? "")?.[1]
        if (name !== undefined)
            out[name] = id === undefined ? null : titles.get(Number(id)) ?? `?${id}`
    }
    return out
}

/**  what the deck actually shows, per slide in order  */
const actual = async (deck: string): Promise<Actual[]> => {
    const state = await readDeckState(await DeckArchive.open(deck))
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const pres = await (zip.file("ppt/presentation.xml") as JSZip.JSZipObject).async("string")
    const sectionOf = new Map<number, string>()
    for (const m of pres.matchAll(/<p14:section name="([^"]*)"[^>]*>([\s\S]*?)<\/p14:section>/g))
        for (const id of (m[2] as string).matchAll(/<p14:sldId id="(\d+)"/g))
            if (!sectionOf.has(Number(id[1])))
                sectionOf.set(Number(id[1]), m[1] as string)
    const out: Actual[] = []
    const titles = new Map(state.slides.map((s) => [ s.id, s.title ?? "" ]))
    for (const s of state.slides) {
        const rels = await zip.file(`ppt/slides/_rels/${path.posix.basename(s.part)}.rels`)?.async("string") ?? ""
        let image: string | null = null
        let chart: string | null = null
        let ole: string | null = null
        for (const m of rels.matchAll(/Type="[^"]*\/(image|chart|oleObject)" Target="([^"]+)"/g)) {
            const part = path.posix.normalize(path.posix.join("ppt/slides", m[2] as string))
            const bytes = await (zip.file(part) as JSZip.JSZipObject).async("nodebuffer")
            if (m[1] === "image" && bytes.subarray(0, PIXEL.length).equals(PIXEL))
                image = bytes.subarray(PIXEL.length).toString()
            if (m[1] === "chart")
                chart = /<c:v>(S-[^<]+)<\/c:v>/.exec(bytes.toString())?.[1] ?? "?"
            if (m[1] === "oleObject")
                ole = bytes.toString()
        }
        const doc = parseXml(await (zip.file(s.part) as JSZip.JSZipObject).async("string"))
        out.push({ title: s.title ?? "", notes: s.notes, id: s.id, image, chart, ole, section: sectionOf.get(s.id) ?? null,
            boxes: boxesOf(s.shapes), stack: stackOf(s.shapes), links: linksOf(s.shapes, titles), diagram: diagramOf(s.shapes),
            notesRich: s.notesParagraphs ?? null, fmt: fmtOf(s.shapes), gx: gxOf(s.shapes), comments: commentsOf(s.comments),
            glueOff: glueOff(s.shapes, doc), anims: animsOf(s.animations), transition: s.transition ?? null })
    }
    return out
}

/**  give the slide with a title an embedded OLE object, as PowerPoint writes it  */
const injectOle = async (deck: string, title: string, payload: string): Promise<void> => {
    const slide = (await readDeckState(await DeckArchive.open(deck))).slides.find((s) => s.title === title) as { part: string }
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const text = async (part: string): Promise<string> => await (zip.file(part) as JSZip.JSZipObject).async("string")
    const bin = `ppt/embeddings/fuzzOle-${title}.bin`
    const rels = `ppt/slides/_rels/${path.posix.basename(slide.part)}.rels`
    zip.file(bin, Buffer.from(payload))
    zip.file("[Content_Types].xml", (await text("[Content_Types].xml")).replace("</Types>",
        `<Override PartName="/${bin}" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/></Types>`))
    zip.file(rels, (await text(rels)).replace("</Relationships>",
        `<Relationship Id="rIdFuzzOle" Type="${REL}/oleObject" Target="../embeddings/fuzzOle-${title}.bin"/></Relationships>`))
    zip.file(slide.part, (await text(slide.part)).replace("</p:spTree>",
        "<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"900\" name=\"Objekt\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>"
        + "<p:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"914400\"/></p:xfrm>"
        + "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/presentationml/2006/ole\">"
        + "<p:oleObj progId=\"Package\" r:id=\"rIdFuzzOle\"><p:embed/></p:oleObj>"
        + "</a:graphicData></a:graphic></p:graphicFrame></p:spTree>"))
    writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
}

/**  split the deck into two PowerPoint sections: the first slide, the rest  */
const injectSections = async (deck: string, ids: number[]): Promise<void> => {
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const pres = await (zip.file("ppt/presentation.xml") as JSZip.JSZipObject).async("string")
    const refs = (list: number[]): string => list.map((id) => `<p14:sldId id="${id}"/>`).join("")
    const ext = "<p:ext uri=\"{521415D9-36F7-43E2-AB2F-B90AF26B5E84}\">"
        + "<p14:sectionLst xmlns:p14=\"http://schemas.microsoft.com/office/powerpoint/2010/main\">"
        + `<p14:section name="Erster" id="{11111111-1111-1111-1111-111111111111}"><p14:sldIdLst>${refs(ids.slice(0, 1))}</p14:sldIdLst></p14:section>`
        + `<p14:section name="Rest" id="{22222222-2222-2222-2222-222222222222}"><p14:sldIdLst>${refs(ids.slice(1))}</p14:sldIdLst></p14:section>`
        + "</p14:sectionLst></p:ext>"
    zip.file("ppt/presentation.xml", pres.includes("<p:extLst>")
        ? pres.replace("<p:extLst>", `<p:extLst>${ext}`)
        : pres.replace("</p:presentation>", `<p:extLst>${ext}</p:extLst></p:presentation>`))
    writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
}

/**  expected section of every slide after an apply: slides that kept their
     relative order (the longest increasing run of their old positions, first
     run on ties) keep their section; new, copied and moved slides join the
     section of their predecessor, the first one when they lead the deck  */
const nextSections = (before: Actual[], order: number[], first: string | null): Map<number, string | null> => {
    const oldPos = new Map(before.filter((s) => s.section !== null).map((s, i) => [ s.id, i ]))
    const kept = order.filter((id) => oldPos.has(id))
    const len = kept.map(() => 1)
    const prev = kept.map(() => -1)
    for (let i = 0; i < kept.length; i++)
        for (let j = 0; j < i; j++)
            if ((oldPos.get(kept[j] as number) as number) < (oldPos.get(kept[i] as number) as number) && (len[j] as number) + 1 > (len[i] as number)) {
                len[i] = (len[j] as number) + 1
                prev[i] = j
            }
    const stable = new Set<number>()
    for (let i = len.indexOf(Math.max(0, ...len)); i >= 0; i = prev[i] as number)
        stable.add(kept[i] as number)
    const sectionOf = new Map(before.map((s) => [ s.id, s.section ]))
    const out = new Map<number, string | null>()
    let current = first
    for (const id of order) {
        if (stable.has(id))
            current = sectionOf.get(id) as string
        out.set(id, current)
    }
    return out
}

/**  the expected sections after a slide starts the section `name` (a
     fresh name): it runs up to the next section start, a section left
     without slides goes, a deck without sections gets "Default Section"
     for the slides before it  */
const startSection = (model: Expected[], order: string[], idx: number, name: string, added: boolean): void => {
    if (order.length === 0) {
        if (idx > 0)
            order.push("Default Section")
        order.push(name)
        model.forEach((m, i) => { m.section = i < idx ? "Default Section" : name })
        return
    }
    const from = added ? (idx > 0 ? (model[idx - 1] as Expected).section : null) : (model[idx] as Expected).section
    order.splice(from === null ? 0 : order.indexOf(from) + 1, 0, name)
    ;(model[idx] as Expected).section = name
    for (let j = idx + 1; from !== null && j < model.length && (model[j] as Expected).section === from; j++)
        (model[j] as Expected).section = name
    if (from !== null && !model.some((m) => m.section === from))
        order.splice(order.indexOf(from), 1)
}

/**  the transitions a round sets, each with the form state reads back  */
const TRANSITIONS: readonly (readonly [ unknown, unknown ])[] = [
    [ { type: "fade" }, { type: "fade", dir: "smoothly" } ],
    [ { type: "push", dir: "left" }, { type: "push", dir: "left" } ],
    [ { type: "morph", by: "word" }, { type: "morph", by: "word" } ],
    [ { type: "wipe", duration: 2, advance: { after: 3 } }, { type: "wipe", dir: "left", duration: 2, advance: { after: 3 } } ],
    [ { type: "vortex", dir: "top", advance: { click: false, after: 1.5 } }, { type: "vortex", dir: "top", advance: { click: false, after: 1.5 } } ],
    [ "none", null ],
    [ { type: "none", advance: { after: 4 } }, { type: "none", advance: { after: 4 } } ]
]

/**  the model reference of an address an anim.set step names  */
const refFor = (refs: AnimRef[], address: (ref: AnimRef) => unknown, target: unknown): AnimRef =>
    refs.find((r) => JSON.stringify(address(r)) === JSON.stringify(target)) as AnimRef

/**  run a seeded random session and compare after every apply  */
const fuzz = async (template: string, tag: string, seed: number, rounds: number): Promise<void> => {
    mkdirSync(TMP, { recursive: true })
    const opts: ExecuteOptions = { templatePath: null, dryRun: false, strict: false, expectRev: null, outFile: null, minFontPt: 8 }
    const deck = path.join(TMP, `fuzz-semantic-${tag}.pptx`)
    writeFileSync(deck, await buildEmptyDeck(template))
    const rnd = prng(seed)
    const pick = (n: number): number => Math.floor(rnd() * n)
    const model: Expected[] = []
    let serial = 0
    const title = (): string => `T${++serial}`
    const ensureImage = (t: string): string => {
        const f = path.join(TMP, `fuzz-semantic-${tag}-${t}.png`)
        writeFileSync(f, Buffer.concat([ PIXEL, Buffer.from(t) ]))
        return f
    }

    const layouts = (await readTemplateInfo(await DeckArchive.open(deck))).layouts
        .map((l) => ({ index: l.index, title: l.placeholders.some((p) => p.kind === "title") }))
    let prev: Actual[] | null = null
    let order: string[] = []
    for (let round = 0; round < rounds; round++) {
        /*  the diagram and animation rounds come three times as often  */
        const draw = pick(36)
        const kind = model.length < 2 ? 0 : draw >= 32 ? 25 + draw % 2 : draw >= 28 ? 21 + draw % 2 : draw >= 22 ? 20 : draw >= 20 ? draw + 3 : draw
        const ops: unknown[] = []
        let oleFor: string | null = null
        let diagramFor: string | null = null
        let childFrame: { title: string, frame: { x: number, y: number } } | null = null

        /*  whether the round sets the sections of the model itself  */
        let sectioned = false
        if (kind === 0 || kind === 6) {
            const t = title()
            const at = pick(model.length + 1)
            const section = model.length >= 2 && rnd() < 0.2 ? `Neu${round}` : null
            ops.push({ op: "slide.add", ref: "n", layout: 1, at, placeholders: { title: { text: t } }, notes: `notes-${t}`,
                ...(section !== null && { section }) })
            const withImage = rnd() < 0.5
            const withChart = rnd() < 0.3
            const withTable = rnd() < 0.3
            const elements: unknown[] = []
            const boxes: Record<string, string> = {}
            if (withImage)
                elements.push({ type: "image", name: "Bild", frame: { x: 1, y: 2, w: 1, h: 1 }, path: ensureImage(t) })
            if (withChart)
                elements.push({ type: "chart", name: "Diagramm", frame: { x: 3, y: 2, w: 4, h: 3 },
                    data: { type: "column", categories: [ "a", "b" ], series: [ { name: `S-${t}`, values: [ 1, 2 ] } ] } })
            if (withTable) {
                const rows = [ [ `c${t}-0`, `c${t}-1` ], [ `c${t}-2`, `c${t}-3` ] ]
                elements.push({ type: "table", name: "Tab", frame: { x: 8, y: 2, w: 3 }, data: { rows } })
                boxes["Tab"] = JSON.stringify(rows)
            }
            if (elements.length > 0)
                ops.push({ op: "el.add", slide: "$n", elements })
            oleFor = rnd() < 0.25 ? t : null
            model.splice(at, 0, { title: t, notes: `notes-${t}`, image: withImage ? t : null, chart: withChart ? `S-${t}` : null,
                ole: oleFor === null ? null : `ole-${t}`, id: null, section: null, boxes, stack: [], links: {}, titled: true, diagram: null,
                anims: { main: [], triggers: [] }, transition: null, notesRich: null, fmt: {}, gx: {}, comments: [] })

            /*  the others keep their sections, the new slide starts its own  */
            if (section !== null) {
                startSection(model, order, at, section, true)
                sectioned = true
            }
        }
        else if (kind === 1) {
            const i = pick(model.length)
            const gone = (model[i] as Expected).title
            ops.push({ op: "slide.rm", slide: `title:${gone}` })
            model.splice(i, 1)

            /*  links to the removed slide are dropped  */
            for (const m of model)
                for (const [ name, to ] of Object.entries(m.links))
                    if (to === gone)
                        m.links[name] = null
        }
        else if (kind === 2) {
            const i = pick(model.length)
            const to = pick(model.length)
            ops.push({ op: "slide.move", slide: `title:${(model[i] as Expected).title}`, to })
            const [ moved ] = model.splice(i, 1)
            model.splice(to, 0, moved as Expected)
        }
        else if (kind === 3 && model.some((m) => m.titled)) {
            /*  a copy retitled by a fill: of a slide whose layout has a
                title placeholder  */
            const picked = pick(model.length)
            const i = (model[picked] as Expected).titled ? picked : model.findIndex((m) => m.titled)
            const src = model[i] as Expected
            const t = title()
            ops.push({ op: "slide.copy", slide: `title:${src.title}`, ref: "c" },
                { op: "slide.fill", slide: "$c", placeholders: { title: { text: t } } })
            model.splice(i + 1, 0, { ...src, title: t, id: null, section: null, boxes: { ...src.boxes }, stack: [ ...src.stack ],
                links: { ...src.links }, diagram: structuredClone(src.diagram), anims: structuredClone(src.anims),
                transition: structuredClone(src.transition), notesRich: structuredClone(src.notesRich), fmt: { ...src.fmt },
                gx: { ...src.gx }, comments: [ ...src.comments ] })
        }
        else if (kind === 4) {
            const target = model[pick(model.length)] as Expected
            target.notes = `notes-${target.title}-r${round}`
            target.notesRich = null
            ops.push({ op: "slide.fill", slide: `title:${target.title}`, notes: target.notes })
        }
        else if (kind === 7) {
            const target = model[pick(model.length)] as Expected
            ops.push({ op: "slide.fill", slide: `title:${target.title}`, footer: `Fuß ${round}` })
        }
        else if (kind === 8) {
            const target = model[pick(model.length)] as Expected
            ops.push({ op: "slide.fill", slide: `title:${target.title}`, hidden: rnd() < 0.5 })
        }
        else if (kind === 9) {
            const target = model[pick(model.length)] as Expected
            const back = rnd() < 0.3
            ops.push({ op: "el.add", slide: `title:${target.title}`, elements: [
                { type: "textbox", name: `Box${round}`, frame: { x: 8, y: 5, w: 2, h: 1 }, text: `Box ${round}`, ...(back && { zOrder: "back" }) } ] })
            let text = `Box ${round}`
            if (back)
                target.stack.unshift(`Box${round}`)
            else
                target.stack.push(`Box${round}`)

            /*  sequence: a replace in the same document sees the new box  */
            if (rnd() < 0.3) {
                ops.push({ op: "text.replace", find: "box", replace: "Kiste" })
                text = `Kiste ${round}`
                for (const m of model) {
                    for (const [ name, box ] of Object.entries(m.boxes))
                        if (name.startsWith("Box"))
                            m.boxes[name] = box.replace(/^Box/i, "Kiste")
                    for (const role of ROLES)
                        if (m.diagram !== null)
                            m.diagram.texts[role] = (m.diagram.texts[role] as string).replace(/box/gi, "Kiste")
                }
            }
            target.boxes[`Box${round}`] = `${text}|8|||`
        }
        else if (kind === 10 && model.some((m) => Object.keys(m.boxes).some((b) => b.startsWith("Box")))) {
            /*  el.set text, frame, fill, transparency, alt text and the
                stacking order of a textbox  */
            const target = model.filter((m) => Object.keys(m.boxes).some((b) => b.startsWith("Box")))[0] as Expected
            const name = Object.keys(target.boxes).filter((b) => b.startsWith("Box"))[0] as string
            const [ text, x, fill, alt, transparency ] = (target.boxes[name] as string).split("|")
            const set: Record<string, unknown> = {}
            const next = { text, x, fill, alt, transparency }
            if (rnd() < 0.5)
                next.text = set["text"] = `neu ${round}`
            if (rnd() < 0.5)
                set["frame"] = { x: Number(next.x = String(7 + pick(4) / 4)) }
            if (rnd() < 0.5)
                next.fill = set["fill"] = [ "FFC000", "00B050", "7030A0" ][pick(3)] as string
            if (next.fill !== "" && rnd() < 0.4)
                next.transparency = String(set["transparency"] = 10 * (1 + pick(8)))
            if (rnd() < 0.3) {
                const zOrder = rnd() < 0.5 ? "front" : "back"
                set["zOrder"] = zOrder
                target.stack.splice(target.stack.indexOf(name), 1)
                if (zOrder === "back")
                    target.stack.unshift(name)
                else
                    target.stack.push(name)
            }
            if (rnd() < 0.5 || Object.keys(set).length === 0)
                next.alt = set["altText"] = `alt ${round}`
            ops.push({ op: "el.set", slide: `title:${target.title}`, name, ...set })
            target.boxes[name] = [ next.text, next.x, next.fill, next.alt, next.transparency ].join("|")
        }
        else if (kind === 11 && model.some((m) => m.image !== null)) {
            /*  el.set image: another picture in place  */
            const target = model.filter((m) => m.image !== null)[pick(model.filter((m) => m.image !== null).length)] as Expected
            const tag = `${target.title}-r${round}`
            ops.push({ op: "el.set", slide: `title:${target.title}`, name: "Bild", image: ensureImage(tag) })
            target.image = tag
        }
        else if (kind === 12 && model.some((m) => m.boxes["Tab"] !== undefined)) {
            /*  el.set table cells and rows  */
            const target = model.filter((m) => m.boxes["Tab"] !== undefined)[0] as Expected
            const rows = JSON.parse(target.boxes["Tab"] as string) as string[][]
            const row = pick(rows.length)
            const cols = (rows[0] as string[]).length
            const set: Record<string, unknown> = { cells: [ { row, col: 1, text: `x${round}` } ] }
            ;(rows[row] as string[])[1] = `x${round}`
            if (rnd() < 0.5) {
                const added = [ `a${round}`, `b${round}`, ...[ ...Array(cols - 2).keys() ].map((c) => `c${round}-${c}`) ]
                set["addRows"] = { rows: [ added ] }
                rows.push([ ...added ])
            }
            else if (rows.length > 2) {
                set["removeRows"] = [ 0 ]
                rows.splice(0, 1)
                set["cells"] = [ { row: row === 0 ? 0 : row - 1, col: 1, text: `x${round}` } ]
                if (row === 0)
                    (rows[0] as string[])[1] = `x${round}`
            }
            ops.push({ op: "el.set", slide: `title:${target.title}`, name: "Tab", ...set })

            /*  then a column comes or goes (the table keeps two at least)  */
            if (rnd() < 0.4) {
                if (cols > 2 && rnd() < 0.5) {
                    const col = pick(cols)
                    ops.push({ op: "el.set", slide: `title:${target.title}`, name: "Tab", removeCols: [ col ] })
                    rows.forEach((r) => r.splice(col, 1))
                }
                else {
                    const at = pick(cols + 1)
                    const values = rows.map((_, r) => `k${round}-${r}`)
                    ops.push({ op: "el.set", slide: `title:${target.title}`, name: "Tab", addCols: { at, cols: [ values ] } })
                    rows.forEach((r, i) => r.splice(at, 0, values[i] as string))
                }
            }
            target.boxes["Tab"] = JSON.stringify(rows)
        }
        else if (kind === 14) {
            /*  a slide starts a section: a fresh name, or its own (no-op)  */
            const i = pick(model.length)
            const target = model[i] as Expected
            const own = target.section !== null && rnd() < 0.2
            const name = own ? target.section as string : `Teil${round}`
            ops.push({ op: "slide.fill", slide: `title:${target.title}`, section: name })
            if (!own)
                startSection(model, order, i, name, false)
            sectioned = true
        }
        else if (kind === 15 && order.length > 0) {
            const from = order[pick(order.length)] as string
            ops.push({ op: "section.rename", from, to: `Umbenannt${round}` })
            for (const m of model)
                if (m.section === from)
                    m.section = `Umbenannt${round}`
            order[order.indexOf(from)] = `Umbenannt${round}`
            sectioned = true
        }
        else if (kind === 16 && order.length > 0) {
            /*  its slides join the previous section, the next for the first  */
            const k = pick(order.length)
            const name = order[k] as string
            const into = (k > 0 ? order[k - 1] : order[k + 1]) ?? null
            ops.push({ op: "section.rm", name })
            for (const m of model)
                if (m.section === name)
                    m.section = into
            order.splice(k, 1)
            sectioned = true
        }
        else if (kind === 17) {
            /*  a slide link to another slide: a run of a textbox or the
                whole shape, by title or by id  */
            const host = model[pick(model.length)] as Expected
            const others = model.filter((m) => m !== host)
            const to = others[pick(others.length)] as Expected
            const link = to.id !== null && rnd() < 0.3 ? `slide:id:${to.id}` : `slide:title:${to.title}`
            ops.push({ op: "el.add", slide: `title:${host.title}`, elements: [ rnd() < 0.5
                ? { type: "textbox", name: `Link${round}`, frame: { x: 0.5, y: 6, w: 2, h: 0.5 },
                    text: [ { runs: [ { text: `zu ${to.title}`, hyperlink: link } ] } ] }
                : { type: "shape", shape: "rect", name: `Link${round}`, frame: { x: 0.5, y: 6, w: 2, h: 0.5 },
                    text: "zurück", hyperlink: link } ] })
            host.links[`Link${round}`] = to.title
        }
        else if (kind === 5) {
            /*  a layout change: the content stays (a title without a
                title placeholder on the new layout too); the op's fill
                addresses the new layout  */
            const target = model[pick(model.length)] as Expected
            const layout = layouts[pick(layouts.length)] as { index: number, title: boolean }
            const retitle = layout.title && rnd() < 0.5 ? title() : null
            ops.push({ op: "slide.fill", slide: `title:${target.title}`, layout: layout.index,
                ...(retitle !== null && { placeholders: { title: { text: retitle } } }) })
            target.titled = layout.title
            if (retitle !== null) {
                for (const m of model)
                    for (const [ name, to ] of Object.entries(m.links))
                        if (to === target.title)
                            m.links[name] = retitle
                target.title = retitle
            }
        }
        else if (kind === 18 && model.some((m) => m.chart !== null)) {
            /*  el.set data: new series names and values, one or two series  */
            const charted = model.filter((m) => m.chart !== null)
            const target = charted[pick(charted.length)] as Expected
            const name = `S-${target.title}-d${round}`
            const series = [ { name, values: [ round, 1 ] }, ...rnd() < 0.5 ? [ { name: `R${round}`, values: [ 2, round ] } ] : [] ]
            ops.push({ op: "el.set", slide: `title:${target.title}`, name: "Diagramm",
                data: rnd() < 0.5 ? { series } : { categories: [ "x", "y" ], series } })
            target.chart = name
        }
        else if (kind === 19) {
            /*  a diagram: crafted onto a slide, then its ends moved, its
                elements renamed and retexted by path, connectors glued  */
            const drawn = model.filter((m) => m.diagram !== null)
            const target = (drawn.length > 0 && rnd() < 0.8 ? drawn[pick(drawn.length)] : model[pick(model.length)]) as Expected
            const d = target.diagram
            const slide = `title:${target.title}`
            const action = d === null ? -1 : pick(6)
            if (d === null) {
                diagramFor = target.title
                ops.push({ op: "meta.props", set: { title: `diagram ${round}` } })
            }
            else if (action === 0)
                ops.push({ op: "el.set", slide, name: d.names[rnd() < 0.5 ? 10 : 11], frame: { x: 4 + pick(8) / 2, y: 0.5 + pick(8) / 2 } })
            else if (action === 1)
                ops.push({ op: "el.set", slide, name: "Gruppe", frame: { x: 0.5 + pick(4) / 4, y: 0.5 + pick(8) / 4 } })
            else if (action === 2) {
                const frame = { x: 1 + pick(8) / 4, y: 1 + pick(8) / 4 }
                ops.push({ op: "el.set", slide, name: [ "Gruppe", d.names[2] ], frame })
                childFrame = { title: target.title, frame }
            }
            else if (action === 3) {
                const role = ROLES[pick(ROLES.length)] as number
                const name = `Q${round}`
                ops.push({ op: "el.set", slide, name: role < 10 ? [ "Gruppe", d.names[role] ] : d.names[role], rename: name })
                d.names[role] = name
            }
            else if (action === 4) {
                ops.push({ op: "el.set", slide, name: [ "Gruppe", d.names[1] ], text: `kind ${round}` })
                d.texts[1] = `kind ${round}`
            }
            else
                ops.push({ op: "el.add", slide, elements: [ { type: "connector", name: `Glue${round}`, from: { el: d.names[11] },
                    to: { el: [ "Gruppe", d.names[1] ], side: [ "top", "right", "bottom", "left", "auto" ][pick(5)] },
                    route: [ "straight", "elbow", "curved" ][pick(3)] } ] })
        }
        else if (kind === 20) {
            /*  animations: effects appended (main sequence or a trigger),
                a sequence replaced, an element's effects cleared, an
                animated textbox removed -- on textboxes, the picture, the
                chart and the diagram (a group's child by path, renamed
                elements by their current name)  */
            const target = model[pick(model.length)] as Expected
            const slide = `title:${target.title}`
            const d = target.diagram
            const refs: AnimRef[] = [ ...Object.keys(target.boxes).filter((b) => b.startsWith("Box")).map((box) => ({ box })),
                ...target.image !== null ? [ { image: true as const } ] : [], ...target.chart !== null ? [ { chart: true as const } ] : [],
                ...d !== null ? [ { role: 1 }, { role: 10 }, { role: 11 } ] : [] ]
            const address = (ref: AnimRef): unknown => "box" in ref ? (ref.para === true ? { el: ref.box, paragraph: 0 } : ref.box)
                : "image" in ref ? "Bild" : "chart" in ref ? "Diagramm" : ref.role < 10 ? [ "Gruppe", d?.names[ref.role] ] : d?.names[ref.role]
            const effects = [ [ "entrance", "fade", {} ], [ "entrance", "fly", { dir: "left" } ], [ "emphasis", "spin", { amount: 90 } ],
                [ "exit", "wipe", { dir: "top" } ], [ "path", "lineRight", { repeat: 2 } ] ] as const
            const step = (ref: AnimRef): { op: Record<string, unknown>, fx: string } => {
                const [ type, effect, extra ] = effects[pick(effects.length)] as (typeof effects)[number]
                return { op: { target: address(ref), type, effect, ...extra, start: [ "click", "with", "after" ][pick(3)] },
                    fx: `${type}:${effect}` }
            }
            const action = refs.length === 0 ? -1 : pick(8)
            const boxes = refs.filter((r): r is { box: string } => "box" in r)
            if (action === 0 || action === 1) {
                const ref = refs[pick(refs.length)] as AnimRef
                const para = "box" in ref && rnd() < 0.3 ? { box: ref.box, para: true as const } : ref
                const one = step(para)
                const click = action === 1 && boxes.length > 0 ? boxes[pick(boxes.length)] as AnimRef : null
                ops.push({ op: "anim.add", slide, ...one.op, ...click !== null && { on: { click: address(click) } } })
                if (click === null)
                    target.anims.main.push({ fx: one.fx, target: para })
                else {
                    const seq = target.anims.triggers.find((t) => JSON.stringify(t.click) === JSON.stringify(click))
                    if (seq === undefined)
                        target.anims.triggers.push({ click, steps: [ { fx: one.fx, target: para } ] })
                    else
                        seq.steps.push({ fx: one.fx, target: para })
                }
            }
            else if (action === 2) {
                const steps = [ ...Array(1 + pick(2)).keys() ].map(() => step(refs[pick(refs.length)] as AnimRef))
                ops.push({ op: "anim.set", slide, mode: "replace", steps: steps.map((st) => st.op) })
                target.anims.main = steps.map((st) => ({ fx: st.fx, target: refFor(refs, address, st.op.target) }))
            }
            else if (action === 3) {
                const ref = refs[pick(refs.length)] as AnimRef
                ops.push({ op: "anim.clear", slide, target: address(ref) })
                const same = (r: AnimRef): boolean => JSON.stringify({ ...r, para: undefined }) === JSON.stringify({ ...ref, para: undefined })
                target.anims.main = target.anims.main.filter((a) => !same(a.target))
                for (const t of target.anims.triggers)
                    t.steps = t.steps.filter((a) => !same(a.target))
                target.anims.triggers = target.anims.triggers.filter((t) => t.steps.length > 0)
            }
            else if (action === 4 && boxes.length > 0) {
                /*  an animated or triggering textbox goes: its effects and
                    the sequence it triggers with it  */
                const box = (boxes[pick(boxes.length)] as { box: string }).box
                ops.push({ op: "el.rm", slide, name: box })
                target.boxes = Object.fromEntries(Object.entries(target.boxes).filter(([ name ]) => name !== box))
                target.fmt = Object.fromEntries(Object.entries(target.fmt).filter(([ name ]) => name !== box))
                target.stack = target.stack.filter((b) => b !== box)
                const mine = (r: AnimRef): boolean => "box" in r && r.box === box
                target.anims.main = target.anims.main.filter((a) => !mine(a.target))
                target.anims.triggers = target.anims.triggers.filter((t) => !mine(t.click))
                for (const t of target.anims.triggers)
                    t.steps = t.steps.filter((a) => !mine(a.target))
                target.anims.triggers = target.anims.triggers.filter((t) => t.steps.length > 0)
            }
            else if (action === 5) {
                ops.push({ op: "anim.clear", slide })
                target.anims = { main: [], triggers: [] }
            }
            else if (action === 6 && boxes.length > 0) {
                /*  a textbox's second paragraph animated, then its text
                    cut to one paragraph: that effect goes along
                    (W_ANIM_DROPPED), the others stay  */
                const box = (boxes[0] as { box: string }).box
                const [ , ...rest ] = (target.boxes[box] as string).split("|")
                ops.push({ op: "el.set", slide, name: box, text: `zwei ${round}\nZeilen` },
                    { op: "anim.add", slide, target: { el: box, paragraph: 1 }, type: "entrance", effect: "fade" },
                    { op: "el.set", slide, name: box, text: `eine ${round}` })
                target.boxes[box] = [ `eine ${round}`, ...rest ].join("|")
            }
            else if (action === 7 && boxes.length > 0) {
                /*  an explainer in place of the main sequence: a textbox
                    shown (whole or its first paragraph), moved and
                    hidden, another one pulsed; what it says replaces the
                    notes paragraph a former explainer wrote  */
                const first = (boxes[pick(boxes.length)] as { box: string }).box
                const others = boxes.filter((b) => b.box !== first)
                const other = others.length === 0 ? null : (others[pick(others.length)] as { box: string }).box
                const para = rnd() < 0.3
                const say = rnd() < 0.6 ? `erklärt r${round}` : null
                ops.push({ op: "anim.explain", slide, mode: "replace", steps: [
                    { show: [ para ? { el: first, paragraph: 0 } : first ], ...say !== null && { say } },
                    { move: { el: first, to: { dx: 0.1 } }, ...other !== null && { highlight: { el: other, style: "pulse" } },
                        ...rnd() < 0.5 && { wait: 0.5 } },
                    { hide: [ first ] } ] })
                target.anims.main = [ { fx: "entrance:fade", target: para ? { box: first, para: true } : { box: first } },
                    ...other !== null ? [ { fx: "emphasis:flashBulb", target: { box: other } } ] : [],
                    { fx: "path:lineRight", target: { box: first } }, { fx: "exit:fade", target: { box: first } } ]
                const lines = target.notes === "" ? [] : target.notes.split("\n")
                const mine = lines.flatMap((line, k) => /^\[\d+\] /.test(line) ? [ k ] : [])
                if (say !== null || mine.length > 0) {
                    const kept = lines.filter((_, k) => !mine.includes(k))
                    const at = mine[0] ?? kept.length
                    target.notes = [ ...kept.slice(0, at), ...say === null ? [] : [ `[1] ${say}` ], ...kept.slice(at) ].join("\n")

                    /*  rich notes keep the format of the other paragraphs  */
                    if (target.notesRich !== null) {
                        const paras = target.notesRich.filter((_, k) => !mine.includes(k))
                        target.notesRich = [ ...paras.slice(0, at), ...say === null ? [] : [ { runs: [ { text: `[1] ${say}` } ] } ],
                            ...paras.slice(at) ]
                    }
                }
            }
            else {
                /*  a textbox added and animated in the same document  */
                const box = `Box${round}`
                ops.push({ op: "el.add", slide, elements: [ { type: "textbox", name: box, frame: { x: 8, y: 5, w: 2, h: 1 }, text: `Box ${round}` } ] })
                const one = step({ box })
                ops.push({ op: "anim.add", slide, ...one.op })
                target.boxes[box] = `Box ${round}|8|||`
                target.stack.push(box)
                target.anims.main.push({ fx: one.fx, target: { box } })
            }
        }
        else if (kind === 21) {
            /*  a transition set, replaced or removed; state reads it back  */
            const target = model[pick(model.length)] as Expected
            const [ given, read ] = TRANSITIONS[pick(TRANSITIONS.length)] as (typeof TRANSITIONS)[number]
            ops.push({ op: "slide.fill", slide: `title:${target.title}`, transition: given })
            target.transition = read
        }
        else if (kind === 22 && model.some((m) => m.titled)) {
            /*  slide.morph: a copy retitled, a box moved or added, its
                animations dropped, the Morph transition set  */
            const picked = pick(model.length)
            const i = (model[picked] as Expected).titled ? picked : model.findIndex((m) => m.titled)
            const src = model[i] as Expected
            const t = title()
            const box = Object.keys(src.boxes).find((b) => b.startsWith("Box")) ?? null
            const boxes = { ...src.boxes }
            const stack = [ ...src.stack ]
            let change: Record<string, unknown>
            if (box !== null) {
                const x = String(7 + pick(4) / 4)
                change = { op: "el.set", name: box, frame: { x: Number(x) } }
                const [ text, , fill, alt, transparency ] = (boxes[box] as string).split("|")
                boxes[box] = [ text, x, fill, alt, transparency ].join("|")
            }
            else {
                change = { op: "el.add", elements: [ { type: "textbox", name: `Box${round}`, frame: { x: 8, y: 5, w: 2, h: 1 },
                    text: `Box ${round}` } ] }
                boxes[`Box${round}`] = `Box ${round}|8|||`
                stack.push(`Box${round}`)
            }
            const by = [ "object", "word", "char" ][pick(3)] as string
            ops.push({ op: "slide.morph", from: `title:${src.title}`, ref: "m", by, changes: [ change ] },
                { op: "slide.fill", slide: "$m", placeholders: { title: { text: t } } })
            model.splice(i + 1, 0, { ...src, title: t, id: null, section: null, boxes, stack, links: { ...src.links },
                diagram: structuredClone(src.diagram), anims: { main: [], triggers: [] }, notesRich: structuredClone(src.notesRich),
                fmt: { ...src.fmt }, gx: { ...src.gx }, comments: [ ...src.comments ],
                transition: { type: "morph", by, duration: 1 } })
        }
        else if (kind === 13) {
            /*  text.replace in the notes of one slide  */
            const target = model[pick(model.length)] as Expected
            ops.push({ op: "text.replace", find: "notes-T", replace: "notiz-T", slide: `title:${target.title}`, notes: true })
            target.notes = target.notes.replace(/notes-T/g, "notiz-T")
            target.notesRich = target.notesRich === null ? null : (target.notesRich as { runs: { text: string }[] }[]).map((p) =>
                ({ ...p, runs: p.runs.map((r) => ({ ...r, text: r.text.replace(/notes-T/g, "notiz-T") })) }))
        }
        else if (kind === 23) {
            /*  rich speaker notes: a bold run, a bullet (a level), a
                coloured italic paragraph  */
            const target = model[pick(model.length)] as Expected
            const level = rnd() < 0.5
            ops.push({ op: "slide.fill", slide: `title:${target.title}`, notes: [
                { runs: [ { text: `notes-${target.title}`, bold: true }, { text: ` r${round}` } ] },
                { text: `Punkt ${round}`, bullet: true, ...level && { level: 1 } },
                { text: "rot", color: "C00000", italic: true } ] })
            target.notes = `notes-${target.title} r${round}\nPunkt ${round}\nrot`
            target.notesRich = [ { runs: [ { text: `notes-${target.title}`, bold: true }, { text: ` r${round}` } ] },
                { runs: [ { text: `Punkt ${round}` } ], bullet: true, ...level && { level: 1 } },
                { runs: [ { text: "rot", italic: true, color: "C00000" } ] } ]
        }
        else if (kind === 24 && model.some((m) => Object.keys(m.boxes).some((b) => b.startsWith("Box")))) {
            /*  el.set text with character spacing, capitals, indents and
                a tab stop, and columns on a textbox: a later el.set text
                keeps them  */
            const hosts = model.filter((m) => Object.keys(m.boxes).some((b) => b.startsWith("Box")))
            const target = hosts[pick(hosts.length)] as Expected
            const names = Object.keys(target.boxes).filter((b) => b.startsWith("Box"))
            const name = names[pick(names.length)] as string
            const charSpacing = [ 1, -0.5, 2.5 ][pick(3)] as number
            const caps = [ "all", "small" ][pick(2)] as string
            const indent = 0.25 * (1 + pick(3))
            const firstLine = [ -0.25, 0.25 ][pick(2)] as number
            const tabs = [ { pos: 1.5, align: "right" } ]
            const columns = 1 + pick(3)
            ops.push({ op: "el.set", slide: `title:${target.title}`, name, columns,
                text: [ { runs: [ { text: `fmt ${round}`, charSpacing, caps } ], indent, firstLine, tabs } ] })
            const [ , x, fill, alt, transparency ] = (target.boxes[name] as string).split("|")
            target.boxes[name] = [ `fmt ${round}`, x, fill, alt, transparency ].join("|")
            target.fmt[name] = JSON.stringify([ columns, charSpacing, caps, indent, firstLine, tabs ])
        }
        else if (kind === 25) {
            /*  el.group and el.ungroup on shapes of their own: two new
                ones (one turned) grouped -- a loose one joins --, a group
                moved, a group ungrouped; the frames `state` reads stay  */
            const target = model[pick(model.length)] as Expected
            const groupOf = (name: string): string => (target.gx[name] as string).split("|")[5] as string
            const groups = [ ...new Set(Object.keys(target.gx).map(groupOf).filter((g) => g !== "")) ]
            const loose = Object.keys(target.gx).filter((n) => groupOf(n) === "")
            const action = groups.length > 0 ? pick(3) : 0
            const slide = `title:${target.title}`
            const set = (name: string, i: number, value: string | number): void => {
                const parts = (target.gx[name] as string).split("|")
                parts[i] = String(value)
                target.gx[name] = parts.join("|")
            }
            if (action === 0) {
                const name = `Gg${round}`
                const elements: unknown[] = []
                for (const suffix of [ "a", "b" ]) {
                    const frame = { x: 1 + pick(8) * 0.5, y: 1 + pick(5) * 0.5, w: 0.5 + pick(4) * 0.25, h: 0.5 + pick(3) * 0.25,
                        ...suffix === "a" && { rotation: 30 * pick(4) } }
                    elements.push({ type: "shape", name: `Gx${round}${suffix}`, shape: "rect", frame, fill: "DDEEFF" })
                    target.gx[`Gx${round}${suffix}`] = [ frame.x, frame.y, frame.w, frame.h, frame.rotation ?? 0, name ].join("|")
                }
                const join = loose.length > 0 && rnd() < 0.5 ? loose[pick(loose.length)] as string : null
                ops.push({ op: "el.add", slide, elements },
                    { op: "el.group", slide, els: [ `Gx${round}a`, `Gx${round}b`, ...join !== null ? [ join ] : [] ], name })
                if (join !== null)
                    set(join, 5, name)
                /*  later ops of the same document address the group's
                    members by their path: one moved down in it; the
                    group ungrouped again  */
                const members = [ `Gx${round}a`, `Gx${round}b`, ...join !== null ? [ join ] : [] ]
                if (rnd() < 0.5) {
                    const member = members[pick(members.length)] as string
                    const y = 1 + pick(5) * 0.5
                    ops.push({ op: "el.set", slide, name: [ name, member ], frame: { y } })
                    set(member, 1, y)
                }
                if (rnd() < 0.3) {
                    ops.push({ op: "el.ungroup", slide, el: name })
                    for (const member of members)
                        set(member, 5, "")
                }
            }
            else if (action === 1) {
                const name = groups[pick(groups.length)] as string
                const state = await readDeckState(await DeckArchive.open(deck))
                const at = state.slides.find((sl) => sl.title === target.title)?.shapes.find((sh) => sh.name === name)
                const dx = 0.25 * (1 + pick(4))
                ops.push({ op: "el.set", slide, name, frame: { x: Math.round(((at?.frame?.x ?? 0) + dx) * 100) / 100 } })
                for (const member of Object.keys(target.gx).filter((n) => groupOf(n) === name))
                    set(member, 0, Math.round((Number((target.gx[member] as string).split("|")[0]) + dx) * 100) / 100)
            }
            else {
                const name = groups[pick(groups.length)] as string
                ops.push({ op: "el.ungroup", slide, el: name })
                const members = Object.keys(target.gx).filter((n) => groupOf(n) === name)
                for (const member of members)
                    set(member, 5, "")
                /*  later ops of the same document address the children at
                    the top level: one moved, the others grouped anew  */
                if (rnd() < 0.5) {
                    const member = members[pick(members.length)] as string
                    const y = 1 + pick(5) * 0.5
                    ops.push({ op: "el.set", slide, name: member, frame: { y } })
                    set(member, 1, y)
                }
                if (members.length > 1 && rnd() < 0.4) {
                    const again = `Gr${round}`
                    ops.push({ op: "el.group", slide, els: members, name: again })
                    for (const member of members)
                        set(member, 5, again)
                }
            }
        }
        else if (kind === 26) {
            /*  a review comment, or a reply to one; state reads them back  */
            const target = model[pick(model.length)] as Expected
            const slide = `title:${target.title}`
            if (target.comments.length > 0 && rnd() < 0.4) {
                const replyTo = pick(target.comments.length)
                ops.push({ op: "comment.add", slide, author: "Max Beispiel", text: `Antwort ${round}`, replyTo })
                target.comments[replyTo] = `${target.comments[replyTo] as string} > Max Beispiel: Antwort ${round}`
            }
            else {
                ops.push({ op: "comment.add", slide, author: "Erika Muster", text: `Kommentar ${round}` })
                target.comments.push(`Erika Muster: Kommentar ${round}`)
            }
        }
        else
            ops.push({ op: "meta.props", set: { title: `round ${round}` } })

        await executeOps(deck, { ops } as never, opts)
        if (oleFor !== null)
            await injectOle(deck, oleFor, `ole-${oleFor}`)
        if (diagramFor !== null) {
            const index = (await readDeckState(await DeckArchive.open(deck))).slides.findIndex((s) => s.title === diagramFor)
            await craftDiagram(deck, index, DIAGRAM, (name) => `d ${name.replace("Box", "Kasten")}`)
            const target = model.find((m) => m.title === diagramFor) as Expected
            target.diagram = { names: { 1: "Kind A", 2: "Kind B", 10: "Box", 11: "Kreis" },
                texts: { 1: "d Kind A", 2: "d Kind B", 10: "d Kasten", 11: "d Kreis" } }
        }
        const got = await actual(deck)
        if (childFrame !== null) {
            const at = (await readDeckState(await DeckArchive.open(deck))).slides.find((s) => s.title === childFrame?.title)
            const child = flat(at?.shapes ?? []).find((sh) => sh.id === DIAGRAM + 2)
            expect(child?.frame, `round ${round}`).toMatchObject(childFrame.frame)
        }
        if (!sectioned) {
            const sections = prev !== null && order.length > 0 ? nextSections(prev, got.map((g) => g.id), order[0] ?? null) : null
            for (const [ i, m ] of model.entries())
                m.section = sections?.get((got[i] as Actual).id) ?? null
        }
        const want = model.map((m, i) => ({ title: m.title, notes: m.notes, image: m.image, chart: m.chart, ole: m.ole,
            id: m.id ?? (got[i] as Actual).id, section: m.section, boxes: m.boxes, stack: m.stack, links: m.links, diagram: m.diagram,
            glueOff: [], anims: expectedAnims(m), transition: m.transition, notesRich: m.notesRich, fmt: m.fmt, gx: m.gx, comments: m.comments }))
        const where = `round ${round} (${JSON.stringify(ops).slice(0, 200)})`
        expect(got, where).toEqual(want)
        expect(await sectionNames(deck), where).toEqual(order)
        for (const [ i, m ] of model.entries())
            m.id = (got[i] as Actual).id
        if (order.length === 0 && model.length >= 2) {
            await injectSections(deck, got.map((g) => g.id))
            order = [ "Erster", "Rest" ]
            model.forEach((m, i) => { m.section = i === 0 ? "Erster" : "Rest" })
        }
        prev = await actual(deck)
        if (round % 10 === 9)
            await expectIntact(deck)
    }
    await expectIntact(deck)
}

describe("semantic fuzz across applies", () => {
    const long = (base: number): number => Math.max(base, (ROUNDS ?? 0) * (SEEDS?.length ?? 1) * 4000)

    it("keeps every slide's content on a PowerPoint-serialized template", async () => {
        const template = await powerPointStyled(FIXTURE)
        for (const seed of SEEDS ?? [ 7 ])
            await fuzz(template, `neutral-${seed}`, seed, ROUNDS ?? 40)
    }, long(120000))

    const privates = existsSync(PRIVATE)
        ? readdirSync(PRIVATE).filter((f) => f.endsWith(".potx")).map((f) => path.join(PRIVATE, f))
        : []
    it.skipIf(privates.length === 0)("keeps every slide's content on the private templates", async () => {
        for (const [ i, tpl ] of privates.entries())
            for (const seed of SEEDS ?? [ 11 ])
                await fuzz(tpl, `private-${i}-${seed}`, seed + i, ROUNDS ?? 20)
    }, long(300000) * Math.max(1, privates.length))
})
