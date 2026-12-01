/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  dev/roundtrip-check.mjs: the maintainer's PowerPoint round trip of the
**  check decks (dev time only: macOS with Microsoft PowerPoint, never at
**  runtime or in CI). Per deck -- one at a time, each checked by `pptc
**  verify --strict` first -- PowerPoint opens a copy in demo/render/,
**  saves it as a presentation of its own (`rt-<deck>-pp.pptx`), exports
**  that as a PDF (`rt-<deck>-pp.pdf`) and closes it by its name without
**  saving; the presentations open before stay untouched (their count and
**  names are checked before and after). A hang or a dialog (no answer
**  within the time limit) stops the run: the deck is closed without
**  saving and reported as defective -- a bug to fix before anything is
**  committed.
**
**  Then the comparison: `pptc state --level full` of the deck and of
**  PowerPoint's save must be equal after the normalisations below (what
**  PowerPoint rewrites by design); and pptc edits PowerPoint's save (an
**  alt text on one element of every slide, so the guards check every
**  slide), which must verify strictly and differ from PowerPoint's save in
**  those alt texts only. The report goes to demo/render/rt-<deck>.json;
**  look at every page of the PDF yourself.
**
**  Normalisations (each one is something PowerPoint rewrites on save):
**  -   `rev`, `file`, the slide `part` names and the shape `id`s: the
**      package and the shape ids are PowerPoint's own after a save;
**  -   a comment's `created` time: PowerPoint writes it with its own
**      precision;
**  -   a picture's `image` (its media part name): PowerPoint renumbers
**      the media parts;
**  -   the text of the slide-number and updating date placeholders:
**      fields whose shown text PowerPoint refreshes on save (the day of
**      the save, the slide's number in place of `‹#›`); a fixed date is
**      compared.
**  NORMALISE and `field` list them with their reasons.
**
**  Usage: node scripts/dev/roundtrip-check.mjs <deck.pptx>...
*/

import { copyFileSync, existsSync, rmSync, statSync, writeFileSync } from "node:fs"
import { spawnSync } from "node:child_process"
import path from "node:path"
import { fileURLToPath } from "node:url"

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..")
const cli = path.join(root, "dst", "pptc.mjs")
const stage = path.join(root, "demo", "render")
const decks = process.argv.slice(2)

if (process.platform !== "darwin" || decks.length === 0) {
    console.error("usage (macOS with Microsoft PowerPoint): node scripts/dev/roundtrip-check.mjs <deck.pptx>...")
    process.exit(1)
}

/*  run an AppleScript with a hard time limit; null on timeout or error  */
const osa = (script, seconds) => {
    const res = spawnSync("perl", [ "-e", "alarm shift; exec @ARGV", String(seconds), "osascript", "-" ],
        { input: script, encoding: "utf8" })
    if (res.status !== 0) {
        console.error(`osascript failed (${res.status ?? res.signal}): ${res.stderr.trim()}`)
        return null
    }
    return res.stdout.replace(/\n$/, "")
}

/*  AppleScript string literal  */
const str = (s) => `"${s.replace(/\\/g, "\\\\").replace(/"/g, "\\\"")}"`

/*  the names of the open presentations  */
const openPresentations = () => {
    const out = osa("tell application \"Microsoft PowerPoint\" to get name of every presentation", 30)
    if (out === null)
        throw new Error("cannot list PowerPoint's presentations")
    return out === "" || out === "missing value" ? [] : out.split(", ")
}

/*  close one presentation by its name, without saving  */
const close = (name) => osa(`tell application "Microsoft PowerPoint" to close presentation ${str(name)} saving no`, 30)

/*  wait until a file exists and its size stays put  */
const settled = (file, seconds) => {
    let last = -1
    for (let i = 0; i < seconds; i++) {
        spawnSync("sleep", [ "1" ])
        const size = existsSync(file) ? statSync(file).size : -1
        if (size > 0 && size === last)
            return true
        last = size
    }
    return false
}

/*  run the CLI, its envelope  */
const pptc = (...args) => JSON.parse(spawnSync(process.execPath, [ cli, ...args ], { encoding: "utf8", maxBuffer: 1 << 28 }).stdout)

/*  what PowerPoint rewrites by design, left out of the comparison: the
    key (a field name) and why  */
const NORMALISE = {
    rev: "the revision hashes the package, which PowerPoint writes anew",
    file: "the file name of the copy",
    part: "PowerPoint renames and renumbers the parts when it saves",
    id: "PowerPoint renumbers shape ids (and slide ids) when it saves",
    created: "PowerPoint writes a comment's time with its own precision",
    image: "the media part a picture shows: PowerPoint renumbers the media parts when it saves"
}

/*  whether a shape's text is a field PowerPoint refreshes when it saves:
    the slide number (its number in place of pptc's `‹#›`), an updating
    date (`dateFormat`, or the layout's date field as the copy caches it,
    M/D/YY) -- it shows the day of the save. A fixed date is compared.  */
const field = (shape) => shape.placeholderKind === "slideNumber" || (shape.placeholderKind === "date"
    && (shape.dateFormat !== undefined || typeof shape.text !== "string" || /^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(shape.text)))

/*  a state with the normalised fields left out  */
const normalise = (value) => {
    if (Array.isArray(value))
        return value.map(normalise)
    if (value === null || typeof value !== "object")
        return value
    const refreshed = field(value)
    return Object.fromEntries(Object.entries(value).filter(([ k ]) => !(k in NORMALISE) && !(refreshed && (k === "text" || k === "paragraphs")))
        .map(([ k, v ]) => [ k, normalise(v) ]))
}

/*  the paths at which two values differ  */
const diff = (a, b, at = "") => {
    if (JSON.stringify(a) === JSON.stringify(b))
        return []
    if (a === null || b === null || typeof a !== "object" || typeof b !== "object" || Array.isArray(a) !== Array.isArray(b))
        return [ { at, was: a, now: b } ]
    const keys = [ ...new Set([ ...Object.keys(a), ...Object.keys(b) ]) ]
    return keys.flatMap((k) => diff(a[k], b[k], `${at}/${k}`))
}

let failed = false
for (const deck of decks) {
    const name = path.basename(deck, ".pptx")
    const report = { deck: name }
    if (pptc("verify", deck, "--strict").ok !== true) {
        console.error(`${name}: pptc verify failed -- not opened in PowerPoint`)
        process.exit(1)
    }
    const copy = path.join(stage, `rt-${name}.pptx`)
    const saved = path.join(stage, `rt-${name}-pp.pptx`)
    const pdf = path.join(stage, `rt-${name}-pp.pdf`)
    const edited = path.join(stage, `rt-${name}-edit.pptx`)
    for (const f of [ saved, pdf, edited ])
        rmSync(f, { force: true })
    copyFileSync(deck, copy)
    const before = openPresentations()
    const res = osa([ "tell application \"Microsoft PowerPoint\"", "with timeout of 300 seconds",
        `open (POSIX file ${str(copy)})`,
        `save presentation ${str(path.basename(copy))} in (POSIX file ${str(saved)}) as save as Open XML presentation`,
        `save presentation ${str(path.basename(saved))} in (POSIX file ${str(pdf)}) as save as PDF`,
        "end timeout", "end tell" ].join("\n"), 330)
    const ok = res !== null && settled(saved, 120) && settled(pdf, 120)
    for (const own of openPresentations().filter((n) => !before.includes(n) && n.startsWith(`rt-${name}`)))
        close(own)
    const after = openPresentations()
    rmSync(copy, { force: true })
    if (after.length !== before.length || after.some((n) => !before.includes(n))) {
        console.error(`${name}: PowerPoint's presentations changed (${before.length} -> ${after.length}) -- check by hand; stopped`)
        process.exit(1)
    }
    if (!ok) {
        console.error(`${name}: DEFECTIVE -- PowerPoint did not open, save or export it (hang, dialog or error); stopped`)
        process.exit(1)
    }

    /*  the state of the deck and of PowerPoint's save  */
    const mine = pptc("state", deck, "--level", "full")
    const theirs = pptc("state", saved, "--level", "full")
    report.verifySaved = pptc("verify", saved, "--strict").ok
    report.stateDiff = diff(normalise(mine.result), normalise(theirs.result))

    /*  pptc edits PowerPoint's save: an alt text on one element of every
        slide (the first one that is no placeholder, else the first)  */
    copyFileSync(saved, edited)
    const ops = (theirs.result?.slides ?? []).flatMap((s, i) => {
        const shape = s.shapes.find((sh) => sh.type !== "placeholder") ?? s.shapes[0]
        return shape === undefined ? [] : [ { op: "el.set", slide: String(i), name: shape.name, altText: "round trip" } ]
    })
    const applied = spawnSync(process.execPath, [ cli, "apply", edited, "--ops", "-" ], { input: JSON.stringify({ ops }), encoding: "utf8" })
    const envelope = JSON.parse(applied.stdout)
    report.edit = { ok: envelope.ok, error: envelope.error ?? null, warnings: (envelope.result?.warnings ?? []).map((w) => w.code) }
    if (envelope.ok === true) {
        report.edit.verify = pptc("verify", edited, "--strict").ok
        const now = pptc("state", edited, "--level", "full")
        report.edit.diff = diff(normalise(theirs.result), normalise(now.result)).filter((d) => !/\/altText$/.test(d.at))
    }
    writeFileSync(path.join(stage, `rt-${name}.json`), `${JSON.stringify(report, null, 2)}\n`)
    const good = report.verifySaved === true && report.stateDiff.length === 0 && report.edit.ok === true && report.edit.verify === true
        && report.edit.diff.length === 0
    failed ||= !good
    console.log(`${name}: opened and saved by PowerPoint; verify ${report.verifySaved ? "ok" : "FAILED"}; state ${report.stateDiff.length === 0
        ? "equal" : `${report.stateDiff.length} difference(s)`}; edit ${report.edit.ok !== true ? `FAILED (${report.edit.error?.code})`
        : report.edit.verify !== true ? "unverified" : report.edit.diff.length === 0 ? "ok" : `${report.edit.diff.length} difference(s)`}`)
}
process.exitCode = failed ? 1 : 0
