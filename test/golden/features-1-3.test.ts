/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Golden: the slide features of release 1.3 on the neutral fixture, a
**  fixed op sequence pinned by its own snapshot (the 1.0.11 and 1.2
**  goldens stay untouched). Phase 1: group children by path, glued
**  connectors (straight, elbow, curved; routed anew when an end moves,
**  unglued when an end goes), border dashes and renames on a crafted
**  diagram slide (groups and connectors glued as PowerPoint glues them).
**  Beyond the generic fingerprint, each apply records the XML facts of
**  every connector (preset, transform, adjustment, glue by element name),
**  of every group (transform with child space), the dashes and names,
**  the frames `state` reports for the groups' children, and the
**  connectors the apply reports rerouted. Phase 2: animations of every
**  type and target on the same diagram, appended to, cleared, replaced,
**  removed with their elements and copied, pinned by the timings written
**  and the flat lists `state` reads back. Phase 3: transitions set,
**  replaced, removed and copied, slide.morph series (changes, `!!`
**  names, the animations dropped), pinned by the transitions written,
**  the form `state` reads back and the pairing reports. Phase 4:
**  anim.explain on a crafted diagram -- shows, hides, paragraph builds,
**  colour highlights and pulses, moves by offsets and along straight and
**  elbow connectors (the token put on the start), waits, a trigger's
**  explainer, re-runs and an append --, pinned by the timings written,
**  the flat lists `state` reads back, the token frames and the notes.
**  Phase 5b: character spacing, capitals, indents, tab stops and text
**  columns written by el.add, el.set and slide.fill, date formats and a
**  fixed date, rich speaker notes continued by anim.explain -- pinned by
**  the XML of the text bodies and the date placeholder, the notes body
**  and what `state` reads back; review comments and replies on a new, a
**  kept and a copied slide, pinned by the comment parts (GUIDs and
**  times masked) and what `state` reads back; text.replace in a crafted
**  SmartArt graphic (data and drawing alike, on a copy, after a removal),
**  pinned by both parts and the nodes `state` reads back. Phase 5c:
**  combination charts (a line on the secondary axis formatted by
**  `axes.y2`, areas, stacked columns and lines on one axis) added and
**  regrouped in place by el.set `data`, pinned by the groups and axes of
**  each chart part and what `state` reads back; el.group and el.ungroup
**  on the crafted diagram (existing and new elements, a group's children
**  one level down, a scaled group's transform baked), pinned by the
**  groups' transforms, the frames `state` reads and the glue; slide
**  backgrounds (a cropped, tiled picture, linear and radial gradients in
**  theme colours, back to the layout's, copied) and crop focus (picture
**  placeholder, el.add image, el.set focus), pinned by the `p:bg` and
**  crop XML and what `state` reads back. Phase 6a: later ops of the
**  document on regrouped elements (members edited, animated, removed by
**  their path; the group moved, renamed, animated; ungrouped children
**  edited, glued, grouped anew, explained; a layout change after the
**  regroups; a formed group removed; slide.morph changes to a group),
**  pinned like the group scenario plus the animations `state` reads.
**  Phase 7 (an entry of its own): sends with rings and pulses, dims and
**  undims, a show item with an effect of its own, a move along a curved
**  connector at one speed, a trigger's ring helper, an append with a
**  recoloured ring, the rings of earlier applies removed with their
**  packet -- pinned like phase 4 plus the frames of the packets, the
**  token and the ring helpers.
**  Updated once in 1.3 for
**  Decision D: chart package hashes only (the chart workbooks lost the
**  table part no sheet lists); the comments entry once for the copy's
**  own creation id (its value in the copy's extension list and monikers).
*/

import { describe, expect, it } from "vitest"
import { mkdirSync, readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import JSZip from "jszip"
import type { Element } from "@xmldom/xmldom"
import { buildEmptyDeck } from "../../src/engine/seed.js"
import { DeckArchive, readDeckState } from "../../src/engine/reader.js"
import { executeOps, type ExecuteOptions } from "../../src/commands/apply.js"
import type { ShapeInfo } from "../../src/core/model.js"
import { elements, firstElement, parseXml } from "../../src/engine/xml.js"
import { expectIntact } from "../util/integrity.js"
import { fingerprint } from "../util/fingerprint.js"
import { craftDiagram } from "../util/crafted.js"
import { craftSmartArt } from "../util/smartart.js"

const here = path.dirname(fileURLToPath(import.meta.url))
const FIXTURE = path.join(here, "..", "fixtures", "neutral-template.pptx")
const TMP = path.join(here, "..", "tmp", "golden-1-3")

const opts: ExecuteOptions = { templatePath: null, dryRun: false, strict: false, expectRev: null, outFile: null, minFontPt: 8 }

/**  mask the UUID suffix of generated shape names  */
const maskName = (name: string): string =>
    name.replace(/-?[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/, "-*")

/**  `name=value` for each present attribute of an element  */
const attrList = (el: Element | null, names: string[]): string =>
    el === null ? "-" : names.filter((n) => el.hasAttribute(n)).map((n) => `${n}=${el.getAttribute(n) ?? ""}`).join(",")

/**  the XML facts of a slide: connectors, groups, dashes and names  */
const slideFacts = (doc: ReturnType<typeof parseXml>): string[] => {
    const nameOf = new Map(elements(doc, "p:cNvPr").map((c) => [ c.getAttribute("id") ?? "", maskName(c.getAttribute("name") ?? "") ]))
    const xfrmFacts = (xfrm: Element | null): string => xfrm === null ? "-" : [ attrList(xfrm, [ "rot", "flipH", "flipV" ]),
        ...[ "a:off", "a:ext", "a:chOff", "a:chExt" ].map((t) => attrList(elements(xfrm, t)[0] ?? null, [ "x", "y", "cx", "cy" ])) ].join("|")
    const out: string[] = []
    for (const cxn of elements(doc, "p:cxnSp")) {
        const glue = [ "a:stCxn", "a:endCxn" ].map((t) => {
            const el = firstElement(cxn, t)
            return el === null ? "-" : `${nameOf.get(el.getAttribute("id") ?? "") ?? "?"}#${el.getAttribute("idx") ?? ""}`
        })
        out.push(`cxn ${maskName(firstElement(cxn, "p:cNvPr")?.getAttribute("name") ?? "")}: `
            + `${firstElement(cxn, "a:prstGeom")?.getAttribute("prst") ?? "-"} adj=${firstElement(cxn, "a:gd")?.getAttribute("fmla") ?? "-"} `
            + `${xfrmFacts(firstElement(cxn, "a:xfrm"))} glue=${glue.join(">")} dash=${firstElement(cxn, "a:prstDash")?.getAttribute("val") ?? "-"}`)
    }
    for (const grp of elements(doc, "p:grpSp"))
        out.push(`grp ${firstElement(grp, "p:cNvPr")?.getAttribute("name") ?? ""}: ${xfrmFacts(firstElement(grp, "a:xfrm"))}`)
    for (const sp of elements(doc, "p:sp")) {
        const dash = firstElement(sp, "a:prstDash")?.getAttribute("val")
        if (dash !== undefined && dash !== null && dash !== "solid")
            out.push(`dash ${maskName(firstElement(sp, "p:cNvPr")?.getAttribute("name") ?? "")}: ${dash}`)
    }
    return out
}

/**  the children of the groups as `state` reports them  */
const childFacts = (shapes: ShapeInfo[]): string[] => shapes.flatMap((sh) => [
    ...sh.path === undefined ? [] : [ `${sh.path.join("/")}: ${JSON.stringify(sh.frame)} ${sh.text ?? ""}` ],
    ...sh.from !== undefined || sh.to !== undefined ? [ `${maskName(sh.name)}: ${JSON.stringify([ sh.from, sh.to, sh.route ])}` ] : [],
    ...childFacts(sh.children ?? []) ])

/**  one apply of the scenario: its ops by the deck's state  */
type Step = { ops: unknown[], craft?: boolean }

const STEPS: Step[] = [
    { ops: [ { op: "slide.add", layout: "DEFAULT", ref: "d" } ], craft: true },
    /*  glued connectors: to existing and new elements, a group's child,
        auto and given sides, all three paths; border dashes  */
    { ops: [ { op: "el.add", slide: "0", elements: [
        { type: "shape", name: "Start", shape: "roundRect", frame: { x: 9, y: 1, w: 2, h: 1 }, text: "Start", border: "333333", dash: "dash" },
        { type: "shape", name: "Ziel", shape: "diamond", frame: { x: 9, y: 4.5, w: 2, h: 1.5 }, text: "Ziel" },
        { type: "textbox", name: "Notiz", frame: { x: 11.5, y: 2.5, w: 1.5, h: 0.6 }, text: "Notiz", border: "999999", dash: "sysDot" },
        { type: "connector", name: "Gerade", from: { el: "Start" }, to: { el: "Ziel" }, endArrow: "triangle" },
        { type: "connector", name: "Winkel", from: { el: "Box", side: "right" }, to: { el: "Ziel", side: "left" }, route: "elbow" },
        { type: "connector", name: "Kurve", from: { el: [ "Gruppe", "Kind A" ], side: "bottom" }, to: { el: "Kreis", side: "left" },
            route: "curved", dash: "longDash" },
        { type: "connector", name: "Frei", from: [ 1, 6.5 ], to: { el: "Kreis", side: "bottom" }, route: "elbow" },
        { type: "connector", name: "Schlaufe", from: { el: "Start", side: "right" }, to: { el: "Notiz", side: "right" }, route: "elbow" }
    ] } ] },
    /*  ends move: in this apply and in later ones -- a glued connector of
        PowerPoint's too; a group's child moves by path  */
    { ops: [
        { op: "el.set", slide: "0", name: "Ziel", frame: { x: 8, y: 5 } },
        { op: "el.set", slide: "0", name: "Box", frame: { y: 0.5 } },
        { op: "el.set", slide: "0", name: [ "Gruppe", "Kind A" ], frame: { x: 0.5, y: 2.5 }, text: "Kind A neu" } ] },
    { ops: [ { op: "el.set", slide: "0", name: "Gruppe", frame: { x: 2, y: 1 } } ] },
    /*  renames, a dash on an existing shape and connector, a nested child  */
    { ops: [
        { op: "el.set", slide: "0", name: "Kreis", rename: "Rund", dash: "dashDot" },
        { op: "el.set", slide: "0", name: [ "Gruppe", "Innen", "Kind C" ], rename: "Kind D", text: "D" },
        { op: "el.set", slide: "0", name: "Pfeil", dash: "dot" },
        { op: "el.set", slide: "0", name: "Rund", frame: { x: 5.5 } } ] },
    /*  an end goes: its connectors stay, unglued at that end; a child goes  */
    { ops: [ { op: "el.rm", slide: "0", name: "Rund" }, { op: "el.rm", slide: "0", name: [ "Gruppe", "Kind B" ] } ] }
]

describe("golden 1.3 features", () => {
    it("matches on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const prints: unknown[] = []
        for (const step of STEPS) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            if (step.craft === true)
                await craftDiagram(deck, 0)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const slides: unknown[] = []
            for (const slide of state.slides)
                slides.push({ facts: slideFacts(parseXml(await (zip.file(slide.part) as JSZip.JSZipObject).async("string"))),
                    children: childFacts(slide.shapes) })
            prints.push({ ops: step.ops, rerouted: result.result.rerouted ?? [], warnings: result.warnings.map((w) => w.code),
                slides, fingerprint: await fingerprint(deck) })
        }
        /*  generated names carry a fresh UUID per run  */
        expect(JSON.parse(JSON.stringify(prints).replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*")))
            .toMatchSnapshot()
    }, 120000)

    /*  phase 2: animations -- effects of every type on new elements, a
        paragraph build, a chart series, a trigger, a group's child; then
        appended to that timeline, one element's effects cleared, a
        sequence replaced, an animated element and a trigger removed, the
        slide copied. Each apply records the slide timings as written and
        the flat lists `state` reads back  */
    it("animates on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3-anim.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const steps: Step[] = [
            { ops: [ { op: "slide.add", layout: "DEFAULT", ref: "d" } ], craft: true },
            { ops: [
                { op: "el.add", slide: "0", elements: [
                    { type: "shape", name: "Eins", shape: "roundRect", frame: { x: 9, y: 1, w: 2, h: 1 }, text: "Eins" },
                    { type: "textbox", name: "Liste", frame: { x: 9, y: 2.5, w: 3, h: 1.5 }, text: "erstens\nzweitens\ndrittens" },
                    { type: "shape", name: "Knopf", shape: "ellipse", frame: { x: 11.5, y: 5.5, w: 1, h: 1 }, text: "Los" },
                    { type: "chart", name: "Balken", frame: { x: 8.5, y: 4.2, w: 2.8, h: 2 }, data: { type: "column", categories: [ "a", "b" ],
                        series: [ { name: "x", values: [ 1, 2 ] }, { name: "y", values: [ 2, 1 ] } ] } }
                ] },
                { op: "anim.set", slide: "0", mode: "append", steps: [
                    { target: "Eins", type: "entrance", effect: "fly", dir: "left" },
                    { target: { el: "Liste", paragraph: "each" }, type: "entrance", effect: "wipe", dir: "left", start: "after" },
                    { target: [ "Gruppe", "Kind A" ], type: "emphasis", effect: "growShrink", amount: 110, start: "with", delay: 0.25 },
                    { target: { el: "Balken", series: 1 }, type: "entrance", effect: "fade", duration: 1 },
                    { target: "Kreis", type: "path", effect: "lineRight", path: "M 0 0 L 0.1 0 E", repeat: 2, autoReverse: true },
                    { target: "Pfeil", type: "exit", effect: "fade", rewind: true }
                ] },
                { op: "anim.add", slide: "0", on: { click: "Knopf" }, target: "Box", type: "emphasis", effect: "changeFillColor",
                    color: "accent2" }
            ] },
            { ops: [
                { op: "anim.add", slide: "0", target: "Box", type: "emphasis", effect: "spin", start: "with" },
                { op: "anim.clear", slide: "0", target: "Kreis" }
            ] },
            { ops: [ { op: "anim.set", slide: "0", mode: "replace", on: { click: "Knopf" }, steps: [
                { target: "Eins", type: "exit", effect: "zoom", dir: "out" } ] } ] },
            { ops: [ { op: "el.rm", slide: "0", name: "Eins" }, { op: "slide.copy", slide: "0" },
                { op: "anim.add", slide: "1", target: "Liste", type: "exit", effect: "fade" } ] },
            { ops: [ { op: "el.rm", slide: "1", name: "Knopf" } ] }
        ]
        const prints: unknown[] = []
        for (const step of steps) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            if (step.craft === true)
                await craftDiagram(deck, 0)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const slides: unknown[] = []
            for (const slide of state.slides) {
                const xml = await (zip.file(slide.part) as JSZip.JSZipObject).async("string")
                slides.push({ timing: /<p:timing>.*<\/p:timing>/s.exec(xml)?.[0] ?? null, animations: slide.animations ?? null })
            }
            prints.push({ ops: step.ops, warnings: result.warnings.map((w) => w.code), slides, fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints).replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*")))
            .toMatchSnapshot()
    }, 120000)

    it("sets transitions and morphs on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3-transitions.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const steps: Step[] = [
            { ops: [
                { op: "slide.add", layout: "DEFAULT", ref: "a", transition: { type: "fade" } },
                { op: "el.add", slide: "$a", elements: [
                    { type: "shape", name: "Kachel", shape: "roundRect", frame: { x: 1, y: 1, w: 3, h: 2 }, text: "Kachel", fill: "accent1" },
                    { type: "textbox", name: "Satz", frame: { x: 1, y: 4, w: 8, h: 1 }, text: "eins zwei drei" },
                    { type: "shape", name: "Punkt", shape: "ellipse", frame: { x: 10, y: 1, w: 1, h: 1 }, fill: "accent2" }
                ] },
                { op: "anim.add", slide: "$a", target: "Punkt", type: "entrance", effect: "fade" },
                { op: "slide.add", layout: "DEFAULT", transition: { type: "push", dir: "left", duration: 0.8, advance: { after: 3 } } }
            ] },
            { ops: [
                { op: "slide.morph", from: "0", ref: "m", by: "word", changes: [
                    { op: "el.set", name: "Kachel", frame: { x: 8, y: 3, w: 4, h: 3 }, fill: "accent3" },
                    { op: "el.set", name: "Satz", text: "eins drei zwei" },
                    { op: "el.rm", name: "Punkt" },
                    { op: "el.add", elements: [ { type: "shape", name: "!!Stern", shape: "star5", frame: { x: 1, y: 5.5, w: 1, h: 1 } } ] }
                ] },
                { op: "slide.morph", from: "$m", duration: 2, advance: { click: false, after: 1 }, changes: [
                    { op: "el.set", name: "Kachel", rename: "!!Kachel" } ] }
            ] },
            { ops: [
                { op: "slide.fill", slide: "0", transition: { type: "vortex", dir: "top" } },
                { op: "slide.fill", slide: "3", transition: "none" },
                { op: "slide.copy", slide: "1" },
                { op: "slide.fill", slide: "2", transition: { type: "none", advance: { after: 5 } } }
            ] }
        ]
        const prints: unknown[] = []
        for (const step of steps) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const slides: unknown[] = []
            for (const slide of state.slides) {
                const xml = await (zip.file(slide.part) as JSZip.JSZipObject).async("string")
                slides.push({ transition: /<\/p:clrMapOvr>(.*?)(?:<p:timing>|<p:extLst>|<\/p:sld>)/s.exec(xml)?.[1] ?? null,
                    state: slide.transition ?? null, animations: slide.animations ?? null, names: slide.shapes.map((sh) => maskName(sh.name)) })
            }
            prints.push({ ops: step.ops, warnings: result.warnings.map((w) => w.code), morph: result.result.morph ?? null, slides,
                fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints).replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*")))
            .toMatchSnapshot()
    }, 120000)

    /*  phase 4: anim.explain -- a request through three tiers on the
        crafted diagram (a token along a straight and an elbow connector,
        highlights, a paragraph build, a wait), a trigger's explainer, a
        re-run that replaces, an append; each apply records the timings
        as written, the flat lists, the token's frame and the notes  */
    it("explains on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3-explain.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const steps: Step[] = [
            { ops: [ { op: "slide.add", layout: "DEFAULT", ref: "d", notes: "Worum es geht." } ], craft: true },
            { ops: [
                { op: "el.add", slide: "0", elements: [
                    { type: "shape", name: "Web", shape: "rect", frame: { x: 8.5, y: 1, w: 1.8, h: 0.9 }, text: "Web", fill: "accent1" },
                    { type: "shape", name: "App", shape: "rect", frame: { x: 11, y: 1, w: 1.8, h: 0.9 }, text: "App", fill: "accent1" },
                    { type: "shape", name: "Daten", shape: "roundRect", frame: { x: 11, y: 4, w: 1.8, h: 1.2 }, text: "DB", fill: "accent3" },
                    { type: "connector", name: "Anfrage", from: { el: "Web", side: "right" }, to: { el: "App", side: "left" },
                        endArrow: "triangle" },
                    { type: "connector", name: "Abfrage", from: { el: "App", side: "bottom" }, to: { el: "Daten", side: "top" },
                        route: "elbow" },
                    { type: "connector", name: "Haken", from: { el: "Web", side: "bottom" }, to: { el: "Daten", side: "left" },
                        route: "elbow" },
                    { type: "shape", name: "Paket", shape: "ellipse", frame: { x: 8, y: 6.5, w: 0.3, h: 0.3 }, fill: "accent2" },
                    { type: "textbox", name: "Satz", frame: { x: 8.5, y: 5.6, w: 2.4, h: 1.2 }, text: "Anfrage\nAbfrage\nAntwort" }
                ] },
                { op: "anim.explain", slide: "0", mode: "replace", steps: [
                    { show: [ "Paket", { el: "Satz", paragraph: 0 } ], move: { el: "Paket", along: "Anfrage" }, say: "Die Anfrage kommt an." },
                    { move: { el: "Paket", along: "Abfrage" }, highlight: { el: "App" }, show: [ { el: "Satz", paragraph: 1 } ],
                        say: "Die App fragt die Datenbank." },
                    { highlight: [ { el: "Daten", style: "pulse" }, { el: [ "Gruppe", "Kind A" ], style: "pulse" } ], wait: 0.5 },
                    { move: { el: "Paket", along: "Haken", reverse: true }, hide: [ "Box" ], show: [ { el: "Satz", paragraph: 2 } ],
                        say: "Die Antwort geht zurück." },
                    { move: { el: "Paket", to: { dx: -0.5, dy: 0.25 } }, hide: [ "Paket" ] }
                ] }
            ] },
            { ops: [ { op: "anim.explain", slide: "0", on: { click: "Kreis" }, mode: "replace", steps: [
                { highlight: { el: "Web", color: "C00000" }, say: "Ein Klick." }, { highlight: { el: "Web", style: "pulse" } } ] } ] },
            { ops: [ { op: "anim.explain", slide: "0", mode: "replace",
                defaults: { show: { effect: "wipe", dir: "left" }, move: { duration: 1.5 } }, steps: [
                    { show: [ "Paket" ], move: { el: "Paket", along: "Anfrage" }, say: "Kürzer." },
                    { move: { el: "Paket", along: "Abfrage" }, hide: [ "Paket" ] } ] } ] },
            { ops: [ { op: "anim.explain", slide: "0", mode: "append", steps: [ { highlight: { el: "App", style: "pulse" }, say: "Noch." } ] },
                { op: "slide.copy", slide: "0" } ] }
        ]
        const prints: unknown[] = []
        for (const step of steps) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            if (step.craft === true)
                await craftDiagram(deck, 0)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const slides: unknown[] = []
            for (const slide of state.slides) {
                const xml = await (zip.file(slide.part) as JSZip.JSZipObject).async("string")
                slides.push({ timing: /<p:timing>.*<\/p:timing>/s.exec(xml)?.[0] ?? null, animations: slide.animations ?? null,
                    token: slide.shapes.find((sh) => sh.name.startsWith("Paket"))?.frame ?? null, notes: slide.notes })
            }
            prints.push({ ops: step.ops, warnings: result.warnings.map((w) => w.code), slides, fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints).replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*")))
            .toMatchSnapshot()
    }, 120000)

    /*  phase 7: richer explainers -- sends with rings and pulses, dims,
        an item's own effect, a curved connector, linear motion, a
        trigger's ring helper, an append, the rings of earlier applies
        removed with their packet  */
    it("explains with sends, rings, dims, item effects, curves and ease on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3-explain-2.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const steps: Step[] = [
            { ops: [ { op: "slide.add", layout: "DEFAULT", ref: "d", notes: "Der Weg einer Anfrage." } ], craft: true },
            { ops: [
                { op: "el.add", slide: "0", elements: [
                    { type: "shape", name: "Web", shape: "rect", frame: { x: 8.5, y: 1, w: 1.8, h: 0.9 }, text: "Web", fill: "accent1" },
                    { type: "shape", name: "App", shape: "rect", frame: { x: 11, y: 1, w: 1.8, h: 0.9 }, text: "App", fill: "accent1" },
                    { type: "shape", name: "Daten", shape: "roundRect", frame: { x: 11, y: 4, w: 1.8, h: 1.2 }, text: "DB", fill: "accent3" },
                    { type: "connector", name: "Anfrage", from: { el: "Web", side: "right" }, to: { el: "App", side: "left" } },
                    { type: "connector", name: "Kurve", from: { el: "Web", side: "bottom" }, to: { el: "Daten", side: "left" },
                        route: "curved" },
                    { type: "shape", name: "Paket", shape: "roundRect", frame: { x: 10, y: 0.5, w: 1.2, h: 0.3 }, text: "GET /",
                        fill: "accent2" },
                    { type: "shape", name: "Punkt", shape: "ellipse", frame: { x: 12.4, y: 0.5, w: 0.2, h: 0.2 }, fill: "accent4" },
                    { type: "shape", name: "Token", shape: "ellipse", frame: { x: 8, y: 6.5, w: 0.3, h: 0.3 }, fill: "accent2" },
                    { type: "shape", name: "Balken", shape: "rect", frame: { x: 8.5, y: 6.9, w: 4, h: 0.2 }, fill: "accent5" }
                ] },
                { op: "anim.explain", slide: "0", mode: "replace", steps: [
                    { send: { el: "Paket", along: "Anfrage" }, highlight: { el: "App" }, say: "Die Anfrage geht los." },
                    { show: [ { el: "Balken", effect: "wipe", dir: "left", duration: 1 } ], dim: [ "Web", "Box" ], say: "Es lädt." },
                    { move: { el: "Token", along: "Kurve", ease: "linear" }, undim: [ "Web" ] },
                    { send: { el: "Paket", along: "Kurve", arrive: "pulse" }, wait: 0.5, say: "Die DB antwortet." }
                ] }
            ] },
            { ops: [ { op: "anim.explain", slide: "0", on: { click: "Kreis" }, mode: "replace", steps: [
                { send: { el: "Punkt", along: "Anfrage", reverse: true }, say: "Ein Klick." } ] } ] },
            { ops: [ { op: "anim.explain", slide: "0", mode: "append", defaults: { move: { ease: "linear" }, send: { ripple: { color: "00B050" } } },
                steps: [ { send: { el: "Paket", along: "Anfrage", reverse: true }, say: "Zurück." } ] } ] },
            { ops: [ { op: "el.rm", slide: "0", name: "Paket" }, { op: "slide.copy", slide: "0" } ] }
        ]
        const prints: unknown[] = []
        for (const step of steps) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            if (step.craft === true)
                await craftDiagram(deck, 0)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const slides: unknown[] = []
            for (const slide of state.slides) {
                const xml = await (zip.file(slide.part) as JSZip.JSZipObject).async("string")
                slides.push({ timing: /<p:timing>.*<\/p:timing>/s.exec(xml)?.[0] ?? null, animations: slide.animations ?? null,
                    frames: slide.shapes.filter((sh) => /^(Token|Paket|Punkt|PptcRipple)/.test(sh.name))
                        .map((sh) => ({ name: maskName(sh.name), frame: sh.frame, border: sh.border ?? null })), notes: slide.notes })
            }
            prints.push({ ops: step.ops, warnings: result.warnings.map((w) => w.code), slides, fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints).replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*")))
            .toMatchSnapshot()
    }, 120000)

    /*  phase 5b: text formats, dates and rich notes  */
    it("formats text, dates and notes on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3-text.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const steps: Step[] = [
            { ops: [
                { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: [ { text: "Gesperrt", charSpacing: 4, caps: "all" } ] } },
                    date: { format: "datetime4" }, notes: [ { runs: [ { text: "Kern:", bold: true }, { text: " langsam sagen" } ] },
                        { text: "erstens", bullet: true }, { text: "zweitens", bullet: true, level: 1 } ] },
                { op: "el.add", slide: "0", elements: [
                    { type: "textbox", name: "Spalten", frame: { x: 1, y: 2, w: 6, h: 2 }, columns: 2, columnGap: 0.3,
                        text: [ { text: "Name\tWert", tabs: [ { pos: 2, align: "right" }, { pos: 3.5, align: "decimal" } ] },
                            { text: "Hängend eingerückt", indent: 0.5, firstLine: -0.5 },
                            { runs: [ { text: "klein", caps: "small" }, { text: " eng", charSpacing: -1 } ], firstLine: 0.25 } ] } ] },
                { op: "slide.add", layout: "CONTENT", date: { fixed: "1. Dezember 2026" }, notes: "nur Text" }
            ] },
            { ops: [
                { op: "el.set", slide: "0", name: "Spalten", columns: 3, text: [ { text: "neu\tzwei", tabs: [ { pos: 1 } ], indent: 0.25 } ] },
                { op: "slide.fill", slide: "1", date: { format: "datetime10" } },
                { op: "slide.fill", slide: "0", date: { fixed: "Q4" } },
                { op: "el.add", slide: "0", elements: [ { type: "shape", name: "Box", shape: "rect", frame: { x: 8, y: 2, w: 2, h: 1 } } ] },
                { op: "anim.explain", slide: "0", mode: "replace", steps: [ { show: [ "Box" ], say: "Die Box." } ] }
            ] }
        ]
        const prints: unknown[] = []
        for (const step of steps) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const slides: unknown[] = []
            for (const slide of state.slides) {
                const xml = await (zip.file(slide.part) as JSZip.JSZipObject).async("string")
                const rels = await (zip.file(slide.part.replace(/slides\/(slide\d+\.xml)$/, "slides/_rels/$1.rels")) as JSZip.JSZipObject)
                    .async("string")
                const notesPart = /notesSlides\/(notesSlide\d+\.xml)/.exec(rels)?.[1]
                const notesXml = notesPart === undefined ? ""
                    : await (zip.file(`ppt/notesSlides/${notesPart}`) as JSZip.JSZipObject).async("string")
                slides.push({ bodies: [ ...xml.matchAll(/<p:txBody>.*?<\/p:txBody>/gs) ].map((m) => m[0]),
                    notesBody: /<p:txBody>.*?<\/p:txBody>/s.exec(notesXml.slice(notesXml.indexOf("type=\"body\"")))?.[0] ?? null,
                    shapes: slide.shapes.map((sh) => ({ name: sh.name.replace(/-[0-9a-f-]{36}$/, ""), columns: sh.columns, columnGap: sh.columnGap,
                        dateFormat: sh.dateFormat, paragraphs: sh.paragraphs })),
                    notes: slide.notes, notesParagraphs: slide.notesParagraphs ?? null, animations: slide.animations ?? null })
            }
            prints.push({ ops: step.ops, warnings: result.warnings.map((w) => w.code), slides, fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints).replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*")))
            .toMatchSnapshot()
    }, 120000)

    /*  phase 5b: review comments  */
    it("comments on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3-comments.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const steps: Step[] = [
            { ops: [ { op: "slide.add", layout: "CONTENT", ref: "a", placeholders: { title: { text: "Eins" } } },
                { op: "comment.add", slide: "$a", author: "Erika Muster", text: "Zahlen prüfen." },
                { op: "slide.add", layout: "CONTENT", placeholders: { title: { text: "Zwei" } } } ] },
            { ops: [ { op: "comment.add", slide: "0", author: "Max Beispiel", initials: "MaB", text: "Geprüft.", replyTo: 0 },
                { op: "comment.add", slide: "1", author: "Erika Muster", text: "Titel?\nZweite Zeile" },
                { op: "slide.copy", slide: "0" },
                { op: "comment.add", slide: "1", author: "Max Beispiel", text: "Kopie." } ] }
        ]
        const mask = (xml: string): string => xml.replace(/\{[0-9A-F-]{36}\}/g, "{GUID}").replace(/created="[^"]*"/g, "created=\"*\"")
        const prints: unknown[] = []
        for (const step of steps) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const parts: Record<string, string> = {}
            for (const name of Object.keys(zip.files).filter((f) => /^ppt\/(comments\/|authors\.xml)/.test(f) && !f.endsWith("/")).sort())
                parts[name] = mask(await (zip.file(name) as JSZip.JSZipObject).async("string"))
            const slides: unknown[] = []
            for (const slide of state.slides) {
                const xml = await (zip.file(slide.part) as JSZip.JSZipObject).async("string")
                slides.push({ extLst: /<p:extLst>(?:(?!<p:extLst>).)*<\/p:extLst><\/p:sld>/s.exec(xml)?.[0] ?? null,
                    comments: (slide.comments ?? []).map((c) => ({ ...c, created: "*", replies: c.replies?.map((r) => ({ ...r, created: "*" })) })) })
            }
            prints.push({ ops: step.ops, warnings: result.warnings.map((w) => w.code), parts, slides, fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints).replace(/"comments:[0-9a-f]{10}"/g, "\"comments:*\"")
            .replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*"))).toMatchSnapshot()
    }, 120000)

    /*  phase 5b: SmartArt text  */
    it("replaces SmartArt text on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3-smartart.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        await executeOps(deck, { ops: [ { op: "slide.add", layout: "Title Only", placeholders: { title: { text: "Ablauf" } } } ] } as never, opts)
        await craftSmartArt(deck, 0, "Diagramm 1", [ { text: "Planen", level: 0 }, { text: "Planen im Team", level: 1 },
            { text: "Bauen", level: 0 }, { text: "Prüfen", level: 0 } ])
        const steps: Step[] = [
            { ops: [ { op: "text.replace", find: "planen", replace: "Entwerfen" } ] },
            { ops: [ { op: "slide.copy", slide: "0" }, { op: "text.replace", find: "Prüfen", replace: "Testen", slide: "1", wholeWord: true } ] },
            { ops: [ { op: "el.rm", slide: "1", name: "Diagramm 1" }, { op: "text.replace", find: "Bauen", replace: "x" } ] }
        ]
        const prints: unknown[] = []
        for (const step of steps) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const parts: Record<string, string> = {}
            for (const name of Object.keys(zip.files).filter((f) => /^ppt\/diagrams\/(data|drawing)\d+\.xml$/.test(f)).sort())
                parts[name] = [ ...(await (zip.file(name) as JSZip.JSZipObject).async("string")).matchAll(/<a:t>([^<]*)<\/a:t>/g) ]
                    .map((m) => m[1]).join("|")
            prints.push({ ops: step.ops, warnings: result.warnings.map((w) => w.code), replacements: result.result.replacements ?? null, parts,
                nodes: state.slides.map((sl) => sl.shapes.find((sh) => sh.smartArt !== undefined)?.smartArt ?? null),
                fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints).replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*")))
            .toMatchSnapshot()
    }, 120000)
    /*  phase 5c: combination charts  */
    it("combines chart types and axes on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3-charts.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const columns = { type: "column", categories: [ "Q1", "Q2", "Q3" ], series: [ { name: "Umsatz", values: [ 10, 20, 30 ] },
            { name: "Marge", values: [ 0.1, 0.15, 0.2 ] } ] }
        const steps: Step[] = [
            { ops: [ { op: "slide.add", layout: "DEFAULT", ref: "c" }, { op: "el.add", slide: "$c", elements: [
                { type: "chart", name: "Kombi", frame: { x: 0.5, y: 0.5, w: 6, h: 3.5 }, data: { ...columns, labels: { position: "center" },
                    series: [ columns.series[0], { ...columns.series[1], type: "line", axis: "secondary" } ],
                    axes: { y: { title: "EUR" }, y2: { title: "Marge", min: 0, max: 0.5, format: "0%" } } } },
                { type: "chart", name: "Mix", frame: { x: 6.7, y: 0.5, w: 6, h: 3.5 }, data: { type: "line", categories: [ "a", "b" ],
                    series: [ { name: "L", values: [ 1, 2 ] }, { name: "S", values: [ 2, 1 ], type: "columnStacked" },
                        { name: "F", values: [ 3, 3 ], type: "area" } ] } },
                { type: "chart", name: "Saeulen", frame: { x: 0.5, y: 4.2, w: 6, h: 3 }, data: columns } ] } ] },
            /*  in place: a series to a line on the secondary axis, another
                back to columns  */
            { ops: [ { op: "el.set", slide: "0", name: "Saeulen", data: { series: [ columns.series[0],
                { ...columns.series[1], type: "line", axis: "secondary" } ] } },
            { op: "el.set", slide: "0", name: "Kombi", data: { series: [ columns.series[0], { ...columns.series[1], type: "column",
                axis: "primary" } ] } } ] }
        ]
        const prints: unknown[] = []
        for (const step of steps) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const parts: Record<string, string[]> = {}
            for (const name of Object.keys(zip.files).filter((f) => /^ppt\/charts\/chart\d+\.xml$/.test(f)).sort()) {
                const plot = elements(parseXml(await (zip.file(name) as JSZip.JSZipObject).async("string")), "c:plotArea")[0] as Element
                parts[name] = [ ...elements(plot, "c:ser").map((ser) => `ser ${(ser.parentNode as Element).nodeName} `
                    + `${firstElement(ser, "c:v")?.textContent ?? ""}: ${[ ...(ser.parentNode as Element).childNodes ]
                        .filter((c) => c.nodeName === "c:axId").map((c) => (c as Element).getAttribute("val")).join(",")}`),
                ...[ "c:valAx", "c:catAx" ].flatMap((tag) => elements(plot, tag).map((ax) => `${tag} ${[ "c:axId", "c:delete", "c:axPos",
                    "c:crossAx", "c:crosses" ].map((t) => firstElement(ax, t)?.getAttribute("val") ?? "-").join(" ")} `
                    + `${firstElement(ax, "c:numFmt")?.getAttribute("formatCode") ?? "-"} ${elements(ax, "a:t").map((t) => t.textContent).join("")}`)) ]
            }
            prints.push({ ops: step.ops, warnings: result.warnings.map((w) => w.code), parts,
                charts: state.slides[0]?.shapes.map((sh) => sh.chart ?? null), fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints).replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*")))
            .toMatchSnapshot()
    }, 120000)
    /*  phase 5c: group and ungroup  */
    it("groups and ungroups on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3-groups.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const steps: Step[] = [
            { ops: [ { op: "slide.add", layout: "DEFAULT", ref: "d" } ], craft: true },
            /*  existing and new elements grouped, a group's children one
                level down, the group of a connector's ends  */
            { ops: [ { op: "el.add", slide: "0", elements: [ { type: "shape", name: "Neu", shape: "ellipse", frame: { x: 9, y: 4, w: 1, h: 1 },
                text: "N" } ] },
            { op: "el.group", slide: "0", els: [ "Box", "Kreis", "Neu" ], name: "Paar" },
            { op: "el.group", slide: "0", els: [ [ "Gruppe", "Kind A" ], [ "Gruppe", "Kind B" ] ], name: "Zwei" } ] },
            /*  the outer group ungrouped (its scale baked), a nested one  */
            { ops: [ { op: "el.ungroup", slide: "0", el: "Gruppe" }, { op: "el.ungroup", slide: "0", el: "Paar" } ] },
            { ops: [ { op: "el.ungroup", slide: "0", el: "Zwei" }, { op: "slide.copy", slide: "0" } ] }
        ]
        const prints: unknown[] = []
        for (const step of steps) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            if (step.craft === true)
                await craftDiagram(deck, 0)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const slides: unknown[] = []
            for (const slide of state.slides)
                slides.push({ xml: slideFacts(parseXml(await (zip.file(slide.part) as JSZip.JSZipObject).async("string"))),
                    shapes: slide.shapes.filter((sh) => sh.type !== "placeholder").map((sh) => `${maskName(sh.name)}: ${JSON.stringify(sh.frame)} `
                        + `${sh.rotation ?? 0}`), children: childFacts(slide.shapes) })
            prints.push({ ops: step.ops, warnings: result.warnings.map((w) => w.code), slides, fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints).replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*")))
            .toMatchSnapshot()
    }, 120000)
    /*  phase 6a: later ops of the document on the regrouped elements  */
    it("addresses regrouped elements in the same document on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3-regroup.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const steps: Step[] = [
            { ops: [ { op: "slide.add", layout: "DEFAULT", ref: "d" } ], craft: true },
            /*  a group formed, its members edited, animated and removed by
                their path, the group moved, renamed and animated  */
            { ops: [ { op: "el.add", slide: "0", elements: [ { type: "shape", name: "Neu", shape: "ellipse", frame: { x: 9, y: 4, w: 1, h: 1 },
                text: "N" } ] },
            { op: "el.group", slide: "0", els: [ "Box", "Kreis", "Neu" ], name: "Paar" },
            { op: "el.set", slide: "0", name: [ "Paar", "Box" ], text: "Box neu" },
            { op: "el.set", slide: "0", name: [ "Paar", "Neu" ], fill: "accent2" },
            { op: "anim.add", slide: "0", target: [ "Paar", "Kreis" ], type: "entrance", effect: "fade" },
            { op: "el.set", slide: "0", name: "Paar", frame: { x: 8 }, rename: "Paar 2" },
            { op: "anim.add", slide: "0", target: "Paar 2", type: "emphasis", effect: "teeter", start: "after" },
            { op: "el.rm", slide: "0", name: [ "Paar 2", "Neu" ] } ] },
            /*  a group ungrouped, its children edited, glued to, grouped
                anew and explained; a layout change after the regroups  */
            { ops: [ { op: "el.ungroup", slide: "0", el: "Gruppe" },
                { op: "el.set", slide: "0", name: "Kind A", text: "A neu" },
                { op: "el.set", slide: "0", name: [ "Innen", "Kind C" ], text: "C neu" },
                { op: "el.group", slide: "0", els: [ "Kind A", "Kind B" ], name: "Oben" },
                { op: "el.add", slide: "0", elements: [ { type: "connector", name: "Linie", from: { el: [ "Oben", "Kind A" ] },
                    to: { el: [ "Paar 2", "Kreis" ] }, route: "elbow" } ] },
                { op: "anim.explain", slide: "0", mode: "append", steps: [ { show: [ "Oben" ] }, { highlight: { el: [ "Oben", "Kind B" ],
                    style: "pulse" } } ] },
                { op: "slide.fill", slide: "0", layout: "Title Only", placeholders: { title: { text: "Regroup" } } } ] },
            /*  a formed group removed as its members, a copy by slide.morph
                with a change to a group  */
            { ops: [ { op: "el.group", slide: "0", els: [ "Frei", "Innen" ], name: "Weg" }, { op: "el.rm", slide: "0", name: "Weg" },
                { op: "slide.morph", from: "0", changes: [ { op: "el.set", name: "Oben", frame: { y: 2 } } ] } ] }
        ]
        const prints: unknown[] = []
        for (const step of steps) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            if (step.craft === true)
                await craftDiagram(deck, 0)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const slides: unknown[] = []
            for (const slide of state.slides)
                slides.push({ xml: slideFacts(parseXml(await (zip.file(slide.part) as JSZip.JSZipObject).async("string"))),
                    shapes: slide.shapes.filter((sh) => sh.type !== "placeholder").map((sh) => `${maskName(sh.name)}: ${JSON.stringify(sh.frame)} `
                        + `${sh.rotation ?? 0}`), children: childFacts(slide.shapes), animations: slide.animations ?? null })
            prints.push({ ops: step.ops, warnings: result.warnings.map((w) => w.code), slides, fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints).replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*")))
            .toMatchSnapshot()
    }, 120000)
    /*  phase 5c: backgrounds and crop focus  */
    it("sets backgrounds and crop focus on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-3-backgrounds.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const header = (w: number, h: number): Buffer => {
            const b = Buffer.alloc(33)
            Buffer.from([ 0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a ]).copy(b, 0)
            b.writeUInt32BE(13, 8)
            b.write("IHDR", 12, "latin1")
            b.writeUInt32BE(w, 16)
            b.writeUInt32BE(h, 20)
            return b
        }
        const wide = path.join(TMP, "features-1-3-wide.png")
        const tall = path.join(TMP, "features-1-3-tall.png")
        writeFileSync(wide, header(3200, 900))
        writeFileSync(tall, header(900, 1600))
        const steps: Step[] = [
            { ops: [ { op: "slide.add", layout: "DEFAULT", background: { image: wide, focus: "right" } },
                { op: "slide.add", layout: "DEFAULT", background: { gradient: { stops: [ { color: "accent1" }, { color: "lt1", pos: 70 },
                    { color: "dk2" } ], angle: 45 } } },
                { op: "slide.add", layout: "PICTURE", background: { gradient: { type: "radial", stops: [ { color: "FFFFFF" }, { color: "accent2" } ] } },
                    placeholders: { image: { image: tall, focus: { x: 0.5, y: 0.2 } } } },
                { op: "el.add", slide: "0", elements: [ { type: "image", name: "Bild", path: wide, fit: "crop", focus: "left",
                    frame: { x: 1, y: 1, w: 3, h: 3 } } ] } ] },
            { ops: [ { op: "slide.fill", slide: "0", background: { image: tall, fit: "tile" } },
                { op: "el.set", slide: "0", name: "Bild", focus: "right" },
                { op: "slide.fill", slide: "1", background: "layout" },
                { op: "slide.copy", slide: "2" } ] }
        ]
        const prints: unknown[] = []
        for (const step of steps) {
            const result = await executeOps(deck, { ops: step.ops } as never, opts)
            await expectIntact(deck)
            const state = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const slides: unknown[] = []
            for (const slide of state.slides) {
                const xml = await (zip.file(slide.part) as JSZip.JSZipObject).async("string")
                slides.push({ bg: /<p:bg>.*?<\/p:bg>/s.exec(xml)?.[0].replace(/r:embed="[^"]*"/g, "r:embed=\"*\"") ?? null,
                    background: slide.background ?? null,
                    pictures: slide.shapes.filter((sh) => sh.type === "picture").map((sh) => ({ name: maskName(sh.name), focus: sh.focus ?? null,
                        crop: /<a:srcRect[^>]*>/.exec(xml.slice(xml.indexOf(sh.name)))?.[0] ?? null })) })
            }
            /*  the temp directory masked (the same snapshot on every OS)  */
            const ops = JSON.parse(JSON.stringify(step.ops, (_, v: unknown) => typeof v === "string" && v.startsWith(TMP)
                ? `<tmp>${v.slice(TMP.length).split(path.sep).join("/")}` : v)) as unknown
            prints.push({ ops, warnings: result.warnings.map((w) => w.code), slides,
                media: Object.keys(zip.files).filter((f) => f.startsWith("ppt/media/") && !f.endsWith("/")).length,
                fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints)
            .replace(/-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, "-*"))).toMatchSnapshot()
    }, 120000)
})
