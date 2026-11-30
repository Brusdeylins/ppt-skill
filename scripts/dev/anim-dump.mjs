/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  dev/anim-dump.mjs: the timing of every slide of the generator's decks
**  (demo/render/anim-gen/gen-NN.pptx) with its manifest entry, as one
**  JSON file for inspection (demo/render/anim-gen/dump.json).
**  Usage: node scripts/dev/anim-dump.mjs
*/

import { readFileSync, readdirSync, writeFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import JSZip from "jszip"

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..")
const dir = path.join(root, "demo", "render", "anim-gen")
const out = []
for (const file of readdirSync(dir).filter((f) => /^gen-\d+\.pptx$/.test(f)).sort()) {
    const zip = await JSZip.loadAsync(readFileSync(path.join(dir, file)))
    const manifest = JSON.parse(readFileSync(path.join(dir, file.replace(/\.pptx$/, ".json")), "utf8"))
    for (const [ i, job ] of manifest.entries()) {
        const xml = await zip.file(`ppt/slides/slide${i + 1}.xml`).async("string")
        const at = xml.indexOf("<p:timing>")
        out.push({ file, slide: i + 1, job, timing: at < 0 ? null : xml.slice(at, xml.indexOf("</p:timing>") + 11) })
    }
}
writeFileSync(path.join(dir, "dump.json"), JSON.stringify(out, null, 1) + "\n")
console.log(`${out.length} slides dumped`)
