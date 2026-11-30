/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  dev/video-check.mjs: the maintainer's video check of animation and
**  transition check decks (dev time only: macOS with Microsoft
**  PowerPoint, never at runtime or in CI). Per deck -- one at a time, each
**  checked by `pptc verify --strict` first -- PowerPoint opens a copy,
**  exports it as a movie (AppleScript `save ... as save as movie`) and
**  closes it by its name without saving; the presentations open before
**  stay untouched (their count is checked before and after). The movie
**  lands in demo/render/video/<deck>.mov, its frames (every 0.5 s) and
**  contact sheets in demo/render/video/<deck>/ (scripts/dev/video-frames.swift,
**  AVFoundation -- no other tool) for a look at what each click and
**  transition shows.
**
**  The sandboxed PowerPoint opens and writes only in folders it was
**  granted -- a new one asks with a dialog -- so it never sees the deck
**  where it was built: the copy and the movie go through demo/render/
**  itself, and only node moves the movie on.
**  A hang (no answer within the time limit) stops the run: the deck is
**  closed without saving and reported as defective -- a bug to fix before
**  anything is committed.
**
**  Usage: node scripts/dev/video-check.mjs <deck.pptx>...
*/

import { copyFileSync, existsSync, mkdirSync, renameSync, rmSync, statSync } from "node:fs"
import { spawnSync } from "node:child_process"
import path from "node:path"
import { fileURLToPath } from "node:url"

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..")
const stage = path.join(root, "demo", "render")
const outDir = path.join(root, "demo", "render", "video")
const decks = process.argv.slice(2)

if (process.platform !== "darwin" || decks.length === 0) {
    console.error("usage (macOS with Microsoft PowerPoint): node scripts/dev/video-check.mjs <deck.pptx>...")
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

mkdirSync(outDir, { recursive: true })
for (const deck of decks) {
    const name = path.basename(deck, ".pptx")
    const verify = spawnSync(process.execPath, [ path.join(root, "dst", "pptc.mjs"), "verify", deck, "--strict" ], { encoding: "utf8" })
    if (JSON.parse(verify.stdout).ok !== true) {
        console.error(`${name}: pptc verify failed -- not opened in PowerPoint`)
        process.exit(1)
    }
    const copy = path.join(stage, `video-${name}.pptx`)
    const movie = path.join(stage, `video-${name}.mov`)
    rmSync(movie, { force: true })
    copyFileSync(deck, copy)
    const before = openPresentations()
    const res = osa([ "tell application \"Microsoft PowerPoint\"", "with timeout of 300 seconds",
        `open (POSIX file ${str(copy)})`,
        `save presentation ${str(path.basename(copy))} in (POSIX file ${str(movie)}) as save as movie`,
        "end timeout", "end tell" ].join("\n"), 330)
    const exported = res !== null && settled(movie, 600)
    if (openPresentations().includes(path.basename(copy)))
        close(path.basename(copy))
    const after = openPresentations()
    rmSync(copy, { force: true })
    if (after.length !== before.length || after.some((n) => !before.includes(n)))
        console.error(`${name}: PowerPoint's presentations changed (${before.length} -> ${after.length}) -- check by hand`)
    if (!exported) {
        console.error(`${name}: DEFECTIVE -- PowerPoint did not open or export it (hang, dialog or error); stopped`)
        process.exit(1)
    }
    const target = path.join(outDir, `${name}.mov`)
    renameSync(movie, target)
    const frames = spawnSync("swift", [ path.join(root, "scripts", "dev", "video-frames.swift"), target, path.join(outDir, name), "0.5" ],
        { encoding: "utf8" })
    console.log(`${name}: ${frames.stdout.trim() || frames.stderr.trim()}`)
}
