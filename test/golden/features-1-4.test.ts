/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Golden: the design fields and styles of release 1.4 on the neutral
**  fixture, a fixed op sequence pinned by its own snapshot (the earlier
**  goldens stay untouched): gradient fills and outlines, shadows, glows,
**  corner radii and gradient text written by el.add, the styles `card`,
**  `pill`, `glass` and `heading-rule`, the deck's default style, el.set
**  restyling existing elements and a Morph state -- pinned by the shape
**  properties and run properties written and what `state` reads back.
*/

import { describe, expect, it } from "vitest"
import { mkdirSync, readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import JSZip from "jszip"
import { buildEmptyDeck } from "../../src/engine/seed.js"
import { DeckArchive, readDeckState } from "../../src/engine/reader.js"
import { executeOps, type ExecuteOptions } from "../../src/commands/apply.js"
import { elements, parseXml, serializeElement } from "../../src/engine/xml.js"
import { expectIntact } from "../util/integrity.js"
import { fingerprint } from "../util/fingerprint.js"

const here = path.dirname(fileURLToPath(import.meta.url))
const FIXTURE = path.join(here, "..", "fixtures", "neutral-template.pptx")
const TMP = path.join(here, "..", "tmp", "golden-1-4")

const opts: ExecuteOptions = { templatePath: null, dryRun: false, strict: false, expectRev: null, outFile: null, minFontPt: 8 }

/**  mask the UUID suffix of generated shape names  */
const UUID = /-[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g

/**  a two-stop theme gradient  */
const grad = (angle: number): unknown => ({ gradient: { stops: [ { color: "accent1" }, { color: "accent2" } ], angle } })

const STEPS: unknown[][] = [
    [ { op: "slide.add", layout: "CONTENT", ref: "s", placeholders: { title: { text: [ { text: "Design", gradient: { stops: [
        { color: "accent1" }, { color: "accent2", pos: 60 }, { color: "accent3" } ], angle: 0 } } ] } } },
    { op: "el.add", slide: "$s", elements: [
        { type: "shape", shape: "roundRect", name: "Karte", frame: { x: 0.5, y: 1.8, w: 2.5, h: 1.6 }, text: "Karte", style: "card" },
        { type: "shape", shape: "roundRect", name: "Balken", frame: { x: 3.5, y: 1.8, w: 3, h: 0.3 }, style: "pill" },
        { type: "textbox", name: "Glas", frame: { x: 7, y: 1.8, w: 2.5, h: 1.6 }, text: "Glas", style: "glass" },
        { type: "shape", shape: "line", name: "Linie", frame: { x: 0.5, y: 1.6, w: 9 }, style: "heading-rule" },
        { type: "shape", shape: "ellipse", name: "Kreis", frame: { x: 3.5, y: 3, w: 1.5, h: 1.5 },
            fill: { gradient: { stops: [ { color: "lt1" }, { color: "accent1", transparency: 30 } ], type: "radial" } },
            border: grad(90), borderPt: 1.5, glow: { sizePt: 6 }, shadow: { blurPt: 9, distPt: 2, angle: 90, color: "accent2", transparency: 50 } },
        { type: "shape", shape: "round2SameRect", name: "Lasche", frame: { x: 5.5, y: 3, w: 2, h: 1 }, fill: "accent4", radius: 0.25 },
        { type: "connector", name: "Pfeil", from: { el: "Karte", side: "right" }, to: { el: "Glas" }, route: "elbow", style: "heading-rule",
            endArrow: "triangle" } ] } ],
    [ { op: "meta.props", set: { custom: { pptcDesignStyle: "card" } } },
        { op: "el.add", slide: "0", elements: [ { type: "shape", shape: "rect", name: "Standard", frame: { x: 0.5, y: 5, w: 2, h: 1 }, text: "Standard" },
            { type: "shape", shape: "roundRect", name: "Schlicht", frame: { x: 3, y: 5, w: 2, h: 1 }, style: "plain", fill: "accent5" } ] } ],
    [ { op: "el.set", slide: "0", name: "Schlicht", style: "glass", shadow: "soft" },
        { op: "el.set", slide: "0", name: "Kreis", shadow: "none", glow: "none", fill: grad(45) },
        { op: "el.set", slide: "0", name: "Lasche", radius: "full", border: grad(0) },
        { op: "slide.morph", from: "0", changes: [ { op: "el.set", name: "Balken", style: "card", frame: { y: 2.5 } } ] } ]
]

describe("golden 1.4: design fields and styles", () => {
    it("writes the design fields and styles on an empty deck from the fixture", async () => {
        mkdirSync(TMP, { recursive: true })
        const deck = path.join(TMP, "features-1-4.pptx")
        writeFileSync(deck, await buildEmptyDeck(FIXTURE))
        const prints: unknown[] = []
        for (const ops of STEPS) {
            /*  the names are the generated ones of the deck after its first apply  */
            const state = await readDeckState(await DeckArchive.open(deck))
            const named = JSON.parse(JSON.stringify(ops, (key, v: unknown) => key === "name" && typeof v === "string"
                ? state.slides[0]?.shapes.find((sh) => sh.name.startsWith(`${v}-`))?.name ?? v : v)) as unknown[]
            const result = await executeOps(deck, { ops: named } as never, opts)
            await expectIntact(deck)
            const after = await readDeckState(await DeckArchive.open(deck))
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const slides: unknown[] = []
            for (const slide of after.slides) {
                const doc = parseXml(await (zip.file(slide.part) as JSZip.JSZipObject).async("string"))
                slides.push({
                    spPr: elements(doc, "p:spPr").map(serializeElement),
                    gradientRuns: elements(doc, "a:rPr").filter((rPr) => elements(rPr, "a:gradFill").length > 0).map(serializeElement),
                    shapes: slide.shapes.map((sh) => ({ name: sh.name, fill: sh.fill ?? null, border: sh.border ?? null, borderPt: sh.borderPt ?? null,
                        shadow: sh.shadow ?? null, glow: sh.glow ?? null, radius: sh.radius ?? null, fontColor: sh.fontColor ?? null,
                        runs: sh.paragraphs?.flatMap((p) => p.runs.filter((r) => r.gradient !== undefined)) ?? [] }))
                })
            }
            prints.push({ ops: named, warnings: result.warnings.map((w) => w.code), customProps: after.customProps, slides,
                fingerprint: await fingerprint(deck) })
        }
        expect(JSON.parse(JSON.stringify(prints).replace(UUID, "-*"))).toMatchSnapshot()
    }, 120000)
})
