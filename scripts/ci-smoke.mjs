/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  ci-smoke.mjs: a smoke apply through the built CLI (dst/pptc.mjs) on the
**  neutral fixture, as the CI runs it on Linux, Windows and macOS: an
**  empty deck from the fixture, one ops document from a file (slides, a
**  table, shapes with a glued connector), a move that routes it anew,
**  then `verify --strict` and `state`. Every envelope must be ok. Run
**  `npm run build` first. Usage: node scripts/ci-smoke.mjs
*/

import { mkdtempSync, rmSync, writeFileSync } from "node:fs"
import { spawnSync } from "node:child_process"
import { tmpdir } from "node:os"
import path from "node:path"
import { fileURLToPath } from "node:url"

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..")
const cli = path.join(root, "dst", "pptc.mjs")
const template = path.join(root, "test", "fixtures", "neutral-template.pptx")

/**  run the CLI, fail on a broken envelope or one that is not ok  */
const pptc = (...args) => {
    const res = spawnSync(process.execPath, [ cli, ...args ], { encoding: "utf8" })
    let envelope = null
    try {
        envelope = JSON.parse(res.stdout)
    }
    catch {
        envelope = null
    }
    if (res.status !== 0 || envelope?.ok !== true) {
        console.error(`pptc ${args.join(" ")} failed (exit ${res.status})\n${res.stdout}\n${res.stderr}`)
        process.exit(1)
    }
    return envelope
}

const dir = mkdtempSync(path.join(tmpdir(), "pptc-smoke-"))
try {
    const deck = path.join(dir, "smoke deck.pptx")
    const ops = path.join(dir, "ops.json")
    writeFileSync(ops, JSON.stringify({ ops: [
        { op: "slide.add", layout: "TITLE_SLIDE", ref: "t", placeholders: { title: { text: "Smoke" }, subtitle: { text: "CI" } },
            notes: "Notiz" },
        { op: "slide.add", layout: "DEFAULT", ref: "d" },
        { op: "el.add", slide: "$d", elements: [
            { type: "shape", name: "A", shape: "rect", frame: { x: 1, y: 2, w: 2, h: 1 }, text: "A" },
            { type: "shape", name: "B", shape: "ellipse", frame: { x: 6, y: 4, w: 2, h: 1 }, text: "B", border: "333333", dash: "dash" },
            { type: "connector", name: "AB", from: { el: "A" }, to: { el: "B" }, route: "elbow", endArrow: "triangle" },
            { type: "table", name: "T", frame: { x: 9, y: 1, w: 3 }, data: { headers: [ "k", "v" ], rows: [ [ "a", 1 ] ] } }
        ] }
    ] }))
    pptc("new", deck, "--template", template)
    pptc("apply", deck, "--ops", `@${ops}`)
    const applied = pptc("apply", deck, "-e", JSON.stringify({ op: "el.set", slide: "index:1", name: "B", frame: { y: 5 } }))
    if (applied.result?.rerouted?.[0]?.connectors?.length !== 1)
        throw new Error(`expected one rerouted connector, got ${JSON.stringify(applied.result?.rerouted)}`)
    pptc("verify", deck, "--strict")
    const state = pptc("state", deck, "--level", "full")
    const shapes = state.result?.slides?.[1]?.shapes ?? []
    if (!shapes.some((s) => s.type === "connector" && s.route === "elbow" && s.from?.el?.startsWith("A-")))
        throw new Error("the glued connector is missing from state")
    console.log(`smoke ok: ${state.result.slides.length} slides, ${shapes.length} shapes on slide 2 (${process.platform})`)
}
finally {
    rmSync(dir, { recursive: true, force: true })
}
