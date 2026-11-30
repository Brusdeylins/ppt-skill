/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  dev/trans-gen.mjs: the maintainer's generator of the slide transition
**  catalogue (dev time only: macOS with Microsoft PowerPoint, never at
**  runtime or in CI). Like scripts/dev/anim-gen.mjs it drives PowerPoint
**  through AppleScript on brand-new presentations it creates itself -- one
**  at a time, always closed after saving, nothing else touched:
**
**  -   `gen`: one slide per entry effect of PowerPoint's EPPEntryEffect
**      enumeration as the slide's transition (Morph by object, word and
**      character among them), the effect PowerPoint reports back recorded;
**      then the variants the oracle needs (durations, advance after time
**      with and without a click), saved in batches to
**      demo/render/trans-gen/gen-NN.pptx with a manifest gen-NN.json
**      (slide -> what was asked, what PowerPoint answered);
**  -   `reopen`: every saved batch opened again (a repair dialog would
**      time out), its slides counted, closed without saving
**      (demo/render/trans-gen/reopen.json).
**
**  demo/ is gitignored; the raw decks stay there. The sandboxed PowerPoint
**  writes and opens files only in folders it was granted (a new folder
**  asks with a dialog), so it works in demo/render/anim-gen -- the folder
**  of the animation generator -- and the decks are moved to their own
**  folder afterwards; `reopen` opens copies in demo/render/ itself.
**  `scripts/dev/trans-extract.mjs` turns them into the
**  committed catalogue and oracle fixture.
**
**  Usage: node scripts/dev/trans-gen.mjs gen [first-batch]|reopen
*/

import { copyFileSync, mkdirSync, readFileSync, readdirSync, renameSync, rmSync, writeFileSync } from "node:fs"
import { spawnSync } from "node:child_process"
import path from "node:path"
import { fileURLToPath } from "node:url"

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..")
const outDir = path.join(root, "demo", "render", "trans-gen")
const stage = path.join(root, "demo", "render", "anim-gen")
const sdef = "/Applications/Microsoft PowerPoint.app/Contents/Resources/PowerPoint.sdef"

if (process.platform !== "darwin") {
    console.error("trans-gen runs on macOS with Microsoft PowerPoint only")
    process.exit(1)
}

/*  the enumerators of an enumeration of PowerPoint's scripting dictionary
    (name -> code)  */
const enumeration = (name) => {
    const text = readFileSync(sdef, "utf8")
    const at = text.indexOf(`<enumeration name="${name}"`)
    const body = text.slice(at, text.indexOf("</enumeration>", at))
    return new Map([ ...body.matchAll(/<enumerator name="([^"]+)" code="0x([0-9a-f]{8})"/g) ].map((m) => [ m[1], m[2] ]))
}

/*  the AppleScript literal of an enumerator by its code: raw data (names
    clash with other terms of the dictionary), the four bytes in the
    machine's order  */
const literal = (codes, name) => {
    const hex = codes.get(name)
    if (hex === undefined)
        throw new Error(`unknown enumerator '${name}'`)
    return `«data enum${hex.match(/../g).reverse().join("").toUpperCase()}»`
}

/*  effects that pick at random or stand for "no change"  */
const SKIP = [ "entry effect unset", "entry effect random" ]
const EFFECT_CODES = enumeration("EPPEntryEffect")
const EFFECTS = [ ...EFFECT_CODES.keys() ].filter((e) => !SKIP.includes(e))
const fxLit = (effect) => literal(EFFECT_CODES, effect)

/*  run an AppleScript with a hard time limit; null on timeout or error  */
const osa = (script, seconds) => {
    const res = spawnSync("perl", [ "-e", "alarm shift; exec @ARGV", String(seconds), "osascript", "-" ],
        { input: script, encoding: "utf8", maxBuffer: 64 * 1024 * 1024 })
    if (res.status !== 0) {
        console.error(`osascript failed (${res.status ?? res.signal}): ${res.stderr.trim()}`)
        return null
    }
    return res.stdout.replace(/\n$/, "")
}

/*  the names of the open presentations  */
const openPresentations = () => {
    const out = osa("tell application \"Microsoft PowerPoint\" to get name of every presentation", 30)
    if (out === null)
        throw new Error("cannot list PowerPoint's presentations")
    return out === "" || out === "missing value" ? [] : out.split(", ")
}

/*  close every presentation that was not open before, without saving  */
const closeOwn = (before) => {
    for (const name of openPresentations().filter((n) => !before.includes(n)))
        osa(`tell application "Microsoft PowerPoint" to close presentation "${name}" saving no`, 30)
}

/*  AppleScript string literal  */
const str = (s) => `"${s.replace(/\\/g, "\\\\").replace(/"/g, "\\\"")}"`

/*  the AppleScript preamble of a run: a helper making a slide with a
    neutral rectangle holding text  */
const PREAMBLE = `
on newSlide(p, idx)
    tell application "Microsoft PowerPoint"
        set s to make new slide at end of p with properties {layout:slide layout blank}
        set shp to make new shape at end of s with properties {auto shape type:autoshape rectangle, left position:200, top:150, width:300, height:150}
        set content of text range of text frame of shp to "Slide " & idx
        return s
    end tell
end newSlide
`

/*  the slides of the generation: one per entry effect, then the oracle's
    variants (duration in s, advance on click, advance after s)  */
const jobs = () => {
    const out = EFFECTS.map((effect) => ({ effect }))
    out.push({ effect: "entry effect fade", duration: 2 })
    out.push({ effect: "entry effect push left", duration: 0.5 })
    out.push({ effect: "entry effect vortex left", duration: 3.25 })
    out.push({ effect: "entry effect morph by object", duration: 1.5 })
    out.push({ effect: "entry effect morph by word", duration: 1 })
    out.push({ effect: "entry effect fade", after: 3 })
    out.push({ effect: "entry effect wipe up", after: 2.5, click: false })
    out.push({ effect: "entry effect cut", after: 0, click: false })
    out.push({ effect: "entry effect none", after: 5 })
    out.push({ effect: "entry effect none", click: false })
    out.push({ effect: "entry effect ripple center", duration: 1.25, after: 4 })
    out.push({ effect: "entry effect morph by char", duration: 2, after: 1.5 })
    out.push({ effect: "entry effect page curl double left", duration: 0.75 })
    out.push({ effect: "entry effect fade black", duration: 1 })
    out.push({ effect: "entry effect wipe left", duration: 0.25 })
    out.push({ effect: "entry effect push up", duration: 0.6 })
    out.push({ effect: "entry effect cover right", duration: 0.9 })
    out.push({ effect: "entry effect dissolve", duration: 0.5, after: 2, click: false })
    out.push({ effect: "entry effect morph by object", duration: 0.75 })
    return out
}

/*  the AppleScript of one job on a fresh slide  */
const jobScript = (job, n) => [
    `set s to my newSlide(p, ${n})`,
    "set t to slide show transition of s",
    "set acc to acc & " + str(String(n)),
    "try",
    `set entry effect of t to ${fxLit(job.effect)}`,
    ...job.duration === undefined ? [] : [ `set transition duration of t to ${job.duration}` ],
    ...job.after === undefined ? [] : [ "set advance on time of t to true", `set advance time of t to ${job.after}` ],
    ...job.click === false ? [ "set advance on click of t to false" ] : [],
    "set acc to acc & tab & ((entry effect of t) as string) & tab & ((transition duration of t) as string)",
    "on error e", "set acc to acc & tab & \"!\" & e", "end try",
    "set acc to acc & linefeed"
]

/*  gen: the jobs in batches, each batch one presentation saved to demo/  */
const gen = (first) => {
    const all = jobs()
    const size = 60
    for (let b = first; b * size < all.length; b++) {
        const batch = all.slice(b * size, (b + 1) * size)
        const file = path.join(outDir, `gen-${String(b).padStart(2, "0")}.pptx`)
        const staged = path.join(stage, `trans-${path.basename(file)}`)
        const lines = [ PREAMBLE, "tell application \"Microsoft PowerPoint\"", "with timeout of 600 seconds",
            "set p to make new presentation", "set acc to \"\"" ]
        batch.forEach((job, i) => lines.push(...jobScript(job, i + 1)))
        lines.push(`save p in (POSIX file ${str(staged)})`, `close presentation ${str(path.basename(staged))} saving no`, "return acc",
            "end timeout", "end tell")
        const before = openPresentations()
        const out = osa(lines.join("\n"), 700)
        closeOwn(before)
        if (out === null) {
            console.error(`batch ${b} failed; stopped`)
            process.exit(1)
        }
        renameSync(staged, file)
        const status = out.split("\n").filter((l) => l !== "").map((l) => l.split("\t").slice(1))
        writeFileSync(file.replace(/\.pptx$/, ".json"), JSON.stringify(batch.map((job, i) => ({ ...job, status: status[i] ?? [] })),
            null, 2) + "\n")
        console.log(`batch ${b}: ${batch.length} slides -> ${path.basename(file)}`)
    }
}

/*  reopen: every saved batch opened again in PowerPoint (a deck it would
    repair hangs on the dialog and times out), its slides counted, closed
    without saving; the result lands in reopen.json  */
const reopen = () => {
    const result = {}
    for (const file of readdirSync(outDir).filter((f) => /^gen-\d+\.pptx$/.test(f)).sort()) {
        const staged = path.join(root, "demo", "render", `trans-${file}`)
        copyFileSync(path.join(outDir, file), staged)
        const before = openPresentations()
        const out = osa([ "tell application \"Microsoft PowerPoint\"", "with timeout of 120 seconds",
            `open (POSIX file ${str(staged)})`, `set n to count of slides of presentation ${str(path.basename(staged))}`,
            `close presentation ${str(path.basename(staged))} saving no`, "return n", "end timeout", "end tell" ].join("\n"), 150)
        closeOwn(before)
        rmSync(staged)
        result[file] = out === null ? null : Number(out)
        console.log(`${file}: ${out === null ? "FAILED" : `${out} slides`}`)
    }
    writeFileSync(path.join(outDir, "reopen.json"), JSON.stringify(result, null, 2) + "\n")
}

mkdirSync(outDir, { recursive: true })
const mode = process.argv[2]
if (mode === "gen")
    gen(Number(process.argv[3] ?? "0"))
else if (mode === "reopen")
    reopen()
else {
    console.error("usage: node scripts/dev/trans-gen.mjs gen [first-batch]|reopen")
    process.exit(1)
}
