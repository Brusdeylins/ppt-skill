/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  dev/anim-gen.mjs: the maintainer's generator of the animation effect
**  catalogue (dev time only: macOS with Microsoft PowerPoint, never at
**  runtime or in CI). It drives PowerPoint through AppleScript on brand-new
**  presentations it creates itself -- one at a time, always closed after
**  saving, nothing else touched:
**
**  -   `probe`: one slide per effect of PowerPoint's MsoAnimEffect
**      enumeration, every MsoAnimDirection tried on it (and the exit form
**      of an entrance effect): which directions it takes, its class;
**      written to demo/render/anim-gen/probe.json, the deck not saved;
**  -   `gen`: one slide per effect x option (direction, exit) on a neutral
**      rectangle with text, plus the trigger/timing/build variants the
**      oracle needs (with/after previous, duration, delay, repeat, rewind,
**      auto-reverse, by paragraph, chart by series/category), saved in
**      batches to demo/render/anim-gen/gen-NN.pptx with a manifest
**      gen-NN.json (slide -> what was asked). PowerPoint saves each batch
**      directly into demo/render/ (the folder its sandbox writes
**      reliably); the script moves it into demo/render/anim-gen/.
**
**  demo/ is gitignored and the only folder the sandboxed PowerPoint can
**  write; the raw decks stay there. `scripts/dev/anim-extract.mjs` turns
**  them into the committed catalogue and oracle fixtures.
**
**  -   `reopen`: every saved batch (or the one given) opened again from a
**      copy in demo/render/ (a repair dialog would time out), its slides
**      counted, closed without saving, the copy removed
**      (demo/render/anim-gen/reopen.json).
**
**  Usage: node scripts/dev/anim-gen.mjs probe|gen [first-batch]|reopen [batch]
*/

import { copyFileSync, existsSync, mkdirSync, readFileSync, readdirSync, renameSync, rmSync, writeFileSync } from "node:fs"
import { spawnSync } from "node:child_process"
import path from "node:path"
import { fileURLToPath } from "node:url"

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..")
const renderDir = path.join(root, "demo", "render")
const outDir = path.join(renderDir, "anim-gen")
const sdef = "/Applications/Microsoft PowerPoint.app/Contents/Resources/PowerPoint.sdef"

if (process.platform !== "darwin") {
    console.error("anim-gen runs on macOS with Microsoft PowerPoint only")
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

/*  the AppleScript literal of an enumerator by its code: raw data, as
    several names (horizontal, top, center, ...) clash with other terms
    of the dictionary -- the four bytes in the machine's order  */
const literal = (codes, name) => {
    const hex = codes.get(name)
    if (hex === undefined)
        throw new Error(`unknown enumerator '${name}'`)
    return `\u00ABdata enum${hex.match(/../g).reverse().join("").toUpperCase()}\u00BB`
}

/*  effects that need media, pick at random or stand for "custom"  */
const SKIP = [ "animation type custom", "animation type random effect", "animation type media play",
    "animation type media pause", "animation type media stop" ]
const EFFECT_CODES = enumeration("MsoAnimEffect")
const DIRECTION_CODES = enumeration("MsoAnimDirection")
const EFFECTS = [ ...EFFECT_CODES.keys() ].filter((e) => !SKIP.includes(e)).slice(0, Number(process.env.ANIM_GEN_LIMIT ?? "1000"))
const DIRECTIONS = [ ...DIRECTION_CODES.keys() ].filter((d) => d !== "ordinal mask")
const fxLit = (effect) => literal(EFFECT_CODES, effect)
const dirLit = (dir) => literal(DIRECTION_CODES, dir)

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
    return out === "" ? [] : out.split(", ")
}

/*  close every presentation that was not open before, without saving  */
const closeOwn = (before) => {
    for (const name of openPresentations().filter((n) => !before.includes(n)))
        osa(`tell application "Microsoft PowerPoint" to close presentation "${name}" saving no`, 30)
}

/*  AppleScript string literal  */
const str = (s) => `"${s.replace(/\\/g, "\\\\").replace(/"/g, "\\\"")}"`

/*  the AppleScript preamble of a run: a new presentation in `p`, a
    helper making a slide with a neutral rectangle holding text  */
const PREAMBLE = `
on newSlide(p, idx)
    tell application "Microsoft PowerPoint"
        set s to make new slide at end of p with properties {layout:slide layout blank}
        set shp to make new shape at end of s with properties {auto shape type:autoshape rectangle, left position:200, top:150, width:300, height:150}
        set content of text range of text frame of shp to "Shape " & idx
        return s
    end tell
end newSlide
on paraSlide(p)
    tell application "Microsoft PowerPoint"
        set s to make new slide at end of p with properties {layout:slide layout blank}
        set shp to make new shape at end of s with properties {auto shape type:autoshape rectangle, left position:100, top:80, width:500, height:300}
        set content of text range of text frame of shp to "First" & return & "Second" & return & "Third"
        return s
    end tell
end paraSlide
on plainSlide(p)
    tell application "Microsoft PowerPoint"
        set s to my paraSlide(p)
        set shp to shape 1 of s
        set visible of fill format of shp to false
        return s
    end tell
end plainSlide
`

/*  probe: every effect on its own slide, every direction tried  */
const probe = () => {
    const lines = [ PREAMBLE, "tell application \"Microsoft PowerPoint\"", "with timeout of 1200 seconds",
        "set p to make new presentation", "set acc to \"\"" ]
    EFFECTS.forEach((effect, i) => {
        lines.push(`set s to my newSlide(p, ${i + 1})`, "set shp to shape 1 of s",
            "try",
            `set fx to add effect (main sequence of timeline of s) for shp fx ${fxLit(effect)} trigger on page click`,
            `set acc to acc & ${str(effect)} & tab & (name of fx) & tab & ((direction of effect parameters of fx) as string)`)
        for (const dir of DIRECTIONS)
            lines.push("try", `set direction of effect parameters of fx to ${dirLit(dir)}`,
                `if ((direction of effect parameters of fx) as string) is ${str(dir)} then set acc to acc & tab & ${str(dir)}`,
                "end try")
        lines.push("try", "set exit animation of fx to true",
            "if exit animation of fx then set acc to acc & tab & \"@exit\"", "end try",
            "on error e", `set acc to acc & ${str(effect)} & tab & "!" & e`, "end try",
            "set acc to acc & linefeed")
    })
    lines.push("close p saving no", "return acc", "end timeout", "end tell")
    const before = openPresentations()
    const out = osa(lines.join("\n"), 1300)
    closeOwn(before)
    if (out === null)
        process.exit(1)
    const result = {}
    for (const line of out.split("\n").filter((l) => l !== "")) {
        const [ effect, name, ...rest ] = line.split("\t")
        if (name.startsWith("!")) {
            result[effect] = { error: name.slice(1) }
            continue
        }
        const exit = rest.includes("@exit")
        const dirs = rest.filter((d) => d !== "@exit")
        result[effect] = { name, initial: dirs[0], directions: [ ...new Set(dirs.slice(1)) ], exit }
    }
    writeFileSync(path.join(outDir, "probe.json"), JSON.stringify(result, null, 2) + "\n")
    console.log(`probed ${Object.keys(result).length} effects`)
}

/*  the slides of the generation: one per effect x option, then the
    oracle's variants  */
const jobs = () => {
    const probed = JSON.parse(readFileSync(path.join(outDir, "probe.json"), "utf8"))
    const out = []
    for (const effect of EFFECTS) {
        const p = probed[effect]
        if (p === undefined || p.error !== undefined)
            continue
        /*  the shape effects (box, circle, diamond, plus) take any
            direction, but show only in and out  */
        const dirs = p.directions.length === 0 ? [ null ] : p.directions.length > 8 ? [ "inward", "out" ] : p.directions
        for (const exit of p.exit ? [ false, true ] : [ false ])
            for (const dir of dirs)
                out.push({ effect, dir, exit })
    }
    /*  the oracle: triggers, timing and builds on a few effects  */
    const fly = "animation type fly", fade = "animation type fade", spin = "animation type spin"
    out.push({ effect: fade, seq: [ { trigger: "on page click" }, { trigger: "with previous" }, { trigger: "after previous" } ] })
    out.push({ effect: fly, dir: "left", seq: [ { trigger: "on page click" }, { trigger: "after previous" },
        { trigger: "with previous", duration: 2 }, { trigger: "on page click", exit: true } ] })
    out.push({ effect: fade, seq: [ { trigger: "with previous" }, { trigger: "on page click" } ] })
    out.push({ effect: fade, seq: [ { trigger: "after previous" }, { trigger: "after previous" } ] })
    out.push({ effect: spin, seq: [ { trigger: "on page click", repeat: 3 } ] })
    out.push({ effect: spin, seq: [ { trigger: "on page click", repeat: -1 } ] })
    out.push({ effect: spin, seq: [ { trigger: "on page click", autoReverse: true } ] })
    out.push({ effect: fade, seq: [ { trigger: "on page click", rewind: true } ] })
    out.push({ effect: fly, dir: "down", seq: [ { trigger: "on page click", duration: 1.75 } ] })
    out.push({ effect: "animation type bounce", seq: [ { trigger: "on page click", duration: 3 } ] })
    out.push({ effect: "animation type grow shrink", seq: [ { trigger: "on page click", amount: 2 } ] })
    out.push({ effect: spin, seq: [ { trigger: "on page click", amount: 90 } ] })
    out.push({ effect: "animation type transparency", seq: [ { trigger: "on page click", amount: 0.25 } ] })
    out.push({ effect: fade, para: true, seq: [ { trigger: "on page click" } ] })
    out.push({ effect: fly, dir: "left", para: true, seq: [ { trigger: "after previous" } ] })
    out.push({ effect: fade, para: true, exitPara: true, seq: [ { trigger: "on page click", exit: true } ] })
    out.push({ effect: fly, dir: "left", seq: [ { trigger: "on page click", exit: true, duration: 2 } ] })
    out.push({ effect: "animation type wipe", dir: "up", seq: [ { trigger: "on page click", exit: true, duration: 0.75 } ] })
    out.push({ effect: "animation type bounce", seq: [ { trigger: "on page click", duration: 1.75 } ] })
    out.push({ effect: fly, dir: "right", seq: [ { trigger: "on page click", exit: true, duration: 1.75 } ] })
    out.push({ effect: fade, para: true, plain: true, seq: [ { trigger: "on page click" } ] })
    out.push({ effect: fade, para: true, plain: true, seq: [ { trigger: "with previous" } ] })
    out.push({ effect: fade, plain: true, seq: [ { trigger: "on page click" }, { trigger: "on page click", exit: true },
        { trigger: "with previous" } ] })

    /*  1.3 phase 5: Grow/Shrink sizes (its scale behaviour: PowerPoint
        refuses `amount` on it) and an "after previous" effect following
        an effect that runs longer than its template (a duration, a
        repeat, an auto-reverse)  */
    const grow = "animation type grow shrink"
    out.push({ effect: grow, seq: [ { trigger: "on page click", scale: 200 } ] })
    out.push({ effect: grow, seq: [ { trigger: "on page click", scale: 50 } ] })
    out.push({ effect: grow, seq: [ { trigger: "on page click", scale: 400, duration: 1 } ] })
    out.push({ effect: grow, seq: [ { trigger: "on page click", scale: 200, repeat: 2 }, { trigger: "after previous", effect: fade } ] })
    out.push({ effect: spin, seq: [ { trigger: "on page click", repeat: 3 }, { trigger: "after previous", effect: fade } ] })
    out.push({ effect: fly, dir: "left", seq: [ { trigger: "on page click", duration: 2.5 },
        { trigger: "after previous", effect: fade, duration: 1 }, { trigger: "after previous", effect: spin } ] })
    out.push({ effect: spin, seq: [ { trigger: "on page click", duration: 2, autoReverse: true },
        { trigger: "after previous", effect: fade } ] })
    return out
}

/*  the AppleScript of one job on a fresh slide  */
const jobScript = (job, n) => {
    const lines = [ job.plain ? "set s to my plainSlide(p)" : job.para ? "set s to my paraSlide(p)" : `set s to my newSlide(p, ${n})`,
        "set shp to shape 1 of s",
        "set acc to acc & " + str(String(n)) ]
    const seq = job.seq ?? [ { trigger: "on page click", exit: job.exit } ]
    seq.forEach((step) => {
        const level = job.para ? " level text by first level" : ""
        const effect = step.effect ?? job.effect
        lines.push("try",
            `set fx to add effect (main sequence of timeline of s) for shp fx ${fxLit(effect)}${level} trigger ${step.trigger}`,
            ...job.dir === null || job.dir === undefined || step.effect !== undefined ? []
                : [ `set direction of effect parameters of fx to ${dirLit(job.dir)}` ],
            ...step.exit || job.exit ? [ "set exit animation of fx to true" ] : [],
            ...step.duration === undefined ? [] : [ `set duration of timing of fx to ${step.duration}` ],
            ...step.repeat === undefined ? [] : [ `set repeat count of timing of fx to ${step.repeat === -1 ? 2147483647 : step.repeat}` ],
            ...step.rewind ? [ "set rewind of timing of fx to true" ] : [],
            ...step.autoReverse ? [ "set autoreverse of timing of fx to true" ] : [],
            ...step.amount === undefined ? [] : [ `set amount of effect parameters of fx to ${step.amount}` ],
            ...step.scale === undefined ? [] : [ `set by x of scale effect of animation behavior 1 of fx to ${step.scale}`,
                `set by y of scale effect of animation behavior 1 of fx to ${step.scale}` ],
            "set acc to acc & tab & \"ok\"",
            "on error e", "set acc to acc & tab & \"!\" & e", "end try")
    })
    lines.push("set acc to acc & linefeed")
    return lines
}

/*  gen: the jobs in batches, each batch one presentation saved to demo/  */
const gen = (first) => {
    const all = jobs()
    const size = 60
    for (let b = first; b * size < all.length; b++) {
        const batch = all.slice(b * size, (b + 1) * size)
        const file = path.join(outDir, `gen-${String(b).padStart(2, "0")}.pptx`)
        const saved = path.join(renderDir, path.basename(file))
        const lines = [ PREAMBLE, "tell application \"Microsoft PowerPoint\"", "with timeout of 600 seconds",
            "set p to make new presentation", "set acc to \"\"" ]
        batch.forEach((job, i) => lines.push(...jobScript(job, i + 1)))
        lines.push(`save p in (POSIX file ${str(saved)})`, `close presentation ${str(path.basename(file))} saving no`, "return acc",
            "end timeout", "end tell")
        const before = openPresentations()
        const out = osa(lines.join("\n"), 700)
        closeOwn(before)
        if (out === null || !existsSync(saved)) {
            console.error(`batch ${b} failed; stopped`)
            process.exit(1)
        }
        renameSync(saved, file)
        const status = out.split("\n").filter((l) => l !== "").map((l) => l.split("\t").slice(1))
        writeFileSync(file.replace(/\.pptx$/, ".json"), JSON.stringify(batch.map((job, i) => ({ ...job, status: status[i] ?? [] })),
            null, 2) + "\n")
        console.log(`batch ${b}: ${batch.length} slides -> ${path.basename(file)}`)
    }
}

/*  reopen: every saved batch opened again in PowerPoint (a deck it
    would repair hangs on the dialog and times out), its slides counted,
    closed without saving; the result lands in reopen.json  */
const reopen = (only) => {
    const known = path.join(outDir, "reopen.json")
    const result = only === undefined || !existsSync(known) ? {} : JSON.parse(readFileSync(known, "utf8"))
    for (const file of readdirSync(outDir).filter((f) => /^gen-\d+\.pptx$/.test(f)).sort()) {
        if (only !== undefined && file !== `gen-${String(only).padStart(2, "0")}.pptx`)
            continue
        const copy = path.join(renderDir, file)
        copyFileSync(path.join(outDir, file), copy)
        const before = openPresentations()
        const out = osa([ "tell application \"Microsoft PowerPoint\"", "with timeout of 120 seconds",
            `open (POSIX file ${str(copy)})`, `set n to count of slides of presentation ${str(file)}`,
            `close presentation ${str(file)} saving no`, "return n", "end timeout", "end tell" ].join("\n"), 150)
        closeOwn(before)
        rmSync(copy)
        result[file] = out === null ? null : Number(out)
        console.log(`${file}: ${out === null ? "FAILED" : `${out} slides`}`)
    }
    writeFileSync(path.join(outDir, "reopen.json"), JSON.stringify(result, null, 2) + "\n")
}

mkdirSync(outDir, { recursive: true })
const mode = process.argv[2]
if (mode === "probe")
    probe()
else if (mode === "gen")
    gen(Number(process.argv[3] ?? "0"))
else if (mode === "reopen")
    reopen(process.argv[3] === undefined ? undefined : Number(process.argv[3]))
else {
    console.error("usage: node scripts/dev/anim-gen.mjs probe|gen [first-batch]|reopen [batch]")
    process.exit(1)
}
