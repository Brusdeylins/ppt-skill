/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  dev/anim-extract.mjs: turn the generator's decks (scripts/dev/anim-gen.mjs,
**  demo/render/anim-gen/gen-NN.pptx with their manifests) into the
**  committed effect catalogue and the oracle fixture (dev time only):
**
**  -   src/core/anim/catalogue.ts: one template per effect x option as
**      PowerPoint wrote it -- the effect's time node attributes, its
**      behaviours (target `spid="0"`, time node ids `id="0"`), its
**      default duration and its build entry -- keyed by type, effect
**      name and direction; an option whose XML equals another one's
**      (PowerPoint ignores the direction) is left out, as is a job
**      PowerPoint refused or a deck it did not reopen (reopen.json);
**  -   test/fixtures/anim/oracle.json: the timing of every generated
**      slide (neutral content: rectangles named "Shape N"), which the
**      oracle test reads into the flat step list and writes back.
**
**  Usage: node scripts/dev/anim-extract.mjs
*/

import { mkdirSync, readFileSync, readdirSync, writeFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import JSZip from "jszip"
import { DOMParser, XMLSerializer } from "@xmldom/xmldom"

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..")
const dir = path.join(root, "demo", "render", "anim-gen")
const NS = "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" "
    + "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\""

/*  pptc's names: the class, the effect (PowerPoint's MsoAnimEffect name in
    camel case, a line path by its direction) and the direction (the side
    an effect comes from or goes to, else PowerPoint's name)  */
const TYPES = { entr: "entrance", emph: "emphasis", exit: "exit", path: "path" }
const camel = (s) => s.replace(/ (\w)/g, (_, c) => c.toUpperCase())
const LINES = { left: "lineLeft", right: "lineRight", up: "lineUp", down: "lineDown" }
const effectName = (enumName) => {
    const bare = enumName.replace(/^animation type /, "")
    if (bare.endsWith(" path")) {
        const name = bare.slice(0, -" path".length)
        return LINES[name] ?? camel(name.replace(/^(\d) point star/, "star$1").replace(/^figure 8 four/, "figure8Four")
            .replace(/figure 8/, "figure8").replace(/^s curve (\d)/, "sCurve$1"))
    }
    return camel(bare.replace("constrasting", "contrasting"))
}
const DIRS = { "up": "top", "right": "right", "down": "bottom", "left": "left", "up left": "topLeft", "up right": "topRight",
    "down right": "bottomRight", "down left": "bottomLeft", "horizontal": "horizontal", "vertical": "vertical",
    "inward": "in", "out": "out", "horizontal in": "horizontalIn", "horizontal out": "horizontalOut", "vertical in": "verticalIn",
    "vertical out": "verticalOut", "in slightly": "inSlightly", "in center": "inCenter", "out slightly": "outSlightly",
    "out bottom": "outBottom" }

const parse = (xml) => new DOMParser().parseFromString(xml.replace(/^<p:timing>/, `<p:timing ${NS}>`), "text/xml")
const serialize = (el) => new XMLSerializer().serializeToString(el).replace(/ xmlns:[ap]="[^"]*"/g, "")
const kids = (el) => Array.from(el.childNodes).filter((n) => n.nodeType === 1)
const all = (el, name) => Array.from(el.getElementsByTagName(name))

/*  the total duration of an effect's behaviours: the latest end of a
    time node with a finite duration  */
const span = (effect) => {
    let end = 0
    const walk = (node, at) => {
        for (const c of kids(node)) {
            if (c.nodeName === "p:cTn") {
                const cond = kids(c).find((k) => k.nodeName === "p:stCondLst")
                const delay = Number(cond === undefined ? 0 : kids(cond)[0]?.getAttribute("delay") ?? 0)
                const dur = c.getAttribute("dur")
                const begin = at + (Number.isFinite(delay) ? delay : 0)
                if (dur !== null && /^\d+$/.test(dur))
                    end = Math.max(end, begin + Number(dur))
                walk(c, begin)
            }
            else
                walk(c, at)
        }
    }
    walk(kids(effect).find((k) => k.nodeName === "p:childTnLst"), 0)
    return end
}

const reopened = JSON.parse(readFileSync(path.join(dir, "reopen.json"), "utf8"))
const catalogue = { entrance: {}, emphasis: {}, exit: {}, path: {} }
const keys = new Map()
const oracle = []
const skipped = []
for (const file of readdirSync(dir).filter((f) => /^gen-\d+\.pptx$/.test(f)).sort()) {
    const manifest = JSON.parse(readFileSync(path.join(dir, file.replace(/\.pptx$/, ".json")), "utf8"))
    if (reopened[file] !== manifest.length) {
        skipped.push(`${file}: not reopened`)
        continue
    }
    const zip = await JSZip.loadAsync(readFileSync(path.join(dir, file)))
    for (const [ i, job ] of manifest.entries()) {
        const xml = await zip.file(`ppt/slides/slide${i + 1}.xml`).async("string")
        const at = xml.indexOf("<p:timing>")
        const label = `${job.effect.replace(/^animation type /, "")}${job.dir ? ` ${job.dir}` : ""}${job.exit ? " exit" : ""}`
        if (job.status.some((s) => s.startsWith("!")) || at < 0) {
            skipped.push(`${label}: refused by PowerPoint`)
            continue
        }
        const timing = xml.slice(at, xml.indexOf("</p:timing>") + "</p:timing>".length)
        oracle.push({ name: `${file}#${i + 1} ${job.seq === undefined ? label : `${label} ${JSON.stringify(job.seq)}`}`, timing })
        if (job.seq !== undefined)
            continue

        /*  the one effect of a catalogue slide  */
        const doc = parse(timing)
        const cTn = all(doc, "p:cTn").find((c) => c.hasAttribute("presetClass"))
        const cls = cTn.getAttribute("presetClass")
        const type = TYPES[cls]
        const name = effectName(job.effect)
        const dir = job.dir === null || job.dir === undefined ? "" : DIRS[job.dir]
        const attrs = {}
        for (const a of Array.from(cTn.attributes))
            if (![ "id", "presetID", "presetClass", "presetSubtype", "grpId", "nodeType" ].includes(a.name))
                attrs[a.name] = a.value
        for (const c of all(cTn, "p:cTn"))
            c.setAttribute("id", "0")
        for (const t of all(cTn, "p:spTgt"))
            t.setAttribute("spid", "0")
        const body = kids(cTn).filter((k) => k.nodeName !== "p:stCondLst").map(serialize).join("")
        const bldP = all(doc, "p:bldP")[0]
        const bld = bldP === undefined ? null : Array.from(bldP.attributes).filter((a) => a.name !== "spid" && a.name !== "grpId")
            .map((a) => `${a.name}="${a.value}"`).join(" ")
        const template = { id: Number(cTn.getAttribute("presetID")), sub: Number(cTn.getAttribute("presetSubtype")),
            dur: span(cTn), attrs, grp: cTn.hasAttribute("grpId"), bld, body }
        const key = `${cls}|${template.id}|${template.sub}`
        const same = keys.get(key)
        if (same !== undefined) {
            skipped.push(`${label}: same XML as ${same}`)
            continue
        }
        keys.set(key, `${type} ${name}${dir === "" ? "" : ` ${dir}`}`)
        catalogue[type][name] ??= { default: dir, options: {} }
        catalogue[type][name].options[dir] = template
    }
}

/*  the default option: PowerPoint's initial direction (the probe), else
    the first one  */
const probe = JSON.parse(readFileSync(path.join(dir, "probe.json"), "utf8"))
for (const [ enumName, p ] of Object.entries(probe)) {
    const name = effectName(enumName)
    for (const type of Object.keys(catalogue)) {
        const entry = catalogue[type][name]
        if (entry === undefined)
            continue
        const initial = DIRS[p.initial]
        entry.default = initial !== undefined && entry.options[initial] !== undefined ? initial : Object.keys(entry.options)[0]
    }
}

/*  the catalogue as TypeScript: the behaviours' frequent fragments as
    tokens the engine expands (`TOKENS`), to keep the bundle small  */
const TOKENS = [
    [ "@T", "<p:tgtEl><p:spTgt spid=\"0\"/></p:tgtEl>" ],
    [ "@V", "<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>" ],
    [ "@C", "<p:cTn id=\"0\"" ],
    [ "@B", "<p:cBhvr>" ],
    [ "@b", "</p:cBhvr>" ],
    [ "@A", "<p:anim calcmode=\"lin\" valueType=\"num\">" ],
    [ "@S", "<p:strVal val=\"" ],
    [ "@L", "<p:stCondLst><p:cond delay=\"" ]
]
const pack = (s) => TOKENS.reduce((acc, [ token, text ]) => acc.split(text).join(token), s)
const lines = []
for (const [ type, effects ] of Object.entries(catalogue)) {
    lines.push(`    ${type}: {`)
    for (const [ name, entry ] of Object.entries(effects).sort(([ a ], [ b ]) => a.localeCompare(b))) {
        lines.push(`        ${name}: { default: ${JSON.stringify(entry.default)}, options: {`)
        for (const [ dir, t ] of Object.entries(entry.options))
            lines.push(`            ${JSON.stringify(dir)}: { id: ${t.id}, sub: ${t.sub}, dur: ${t.dur}, attrs: ${JSON.stringify(t.attrs)}, `
                + `grp: ${t.grp}, bld: ${JSON.stringify(t.bld)},\n                body: ${JSON.stringify(pack(t.body))} },`)
        lines.push("        } },")
    }
    lines.push("    },")
}
const count = Object.values(catalogue).reduce((n, effects) => n + Object.values(effects)
    .reduce((m, e) => m + Object.keys(e.options).length, 0), 0)
const ts = `/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/anim/catalogue: the animation effects pptc writes, as PowerPoint
**  itself wrote them -- GENERATED by scripts/dev/anim-extract.mjs from the
**  decks scripts/dev/anim-gen.mjs had PowerPoint create (one slide per
**  effect x option), do not edit. ${count} templates: per type, effect and
**  direction ("" for none) the preset id and subtype, the default
**  duration in ms (the latest end of a behaviour; 0 or 1: fixed), the
**  effect time node's attributes, whether it carries a build group, the
**  attributes of its build entry (null: none) and its behaviours with
**  target \`spid="0"\` and time node ids \`id="0"\` (fragments as \`TOKENS\`).
*/

/**  one effect x option as PowerPoint writes it  */
export interface EffectTemplate {
    /**  presetID and presetSubtype  */
    id: number
    sub: number
    /**  default duration in ms (0 or 1: the effect has no duration)  */
    dur: number
    /**  the effect time node's other attributes (accel, decel, fill)  */
    attrs: Record<string, string>
    /**  whether the effect carries a build group (grpId)  */
    grp: boolean
    /**  the attributes of its p:bldP besides spid and grpId, null: none  */
    bld: string | null
    /**  the effect time node's children after its start condition  */
    body: string
}

/**  an effect with its options (directions) and the default one  */
export interface EffectEntry {
    default: string
    options: Record<string, EffectTemplate>
}

/**  the fragments the bodies are packed with  */
export const TOKENS: readonly (readonly [ string, string ])[] = ${JSON.stringify(TOKENS)}

/**  the catalogue by type and effect name  */
export const CATALOGUE: Record<"entrance" | "emphasis" | "exit" | "path", Record<string, EffectEntry>> = {
${lines.join("\n")}
}
`
writeFileSync(path.join(root, "src", "core", "anim", "catalogue.ts"), ts)
mkdirSync(path.join(root, "test", "fixtures", "anim"), { recursive: true })
writeFileSync(path.join(root, "test", "fixtures", "anim", "oracle.json"), JSON.stringify(oracle, null, 1) + "\n")
writeFileSync(path.join(dir, "skipped.json"), JSON.stringify(skipped, null, 1) + "\n")
console.log(`${count} templates (${Object.entries(catalogue).map(([ t, e ]) => `${t} ${Object.keys(e).length}`).join(", ")} effects), `
    + `${oracle.length} oracle slides, ${skipped.length} skipped`)
