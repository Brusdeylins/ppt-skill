/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  dev/trans-extract.mjs: turn the generator's decks (scripts/dev/trans-gen.mjs,
**  demo/render/trans-gen/gen-NN.pptx with their manifests) into the
**  committed transition catalogue and the oracle fixture (dev time only):
**
**  -   src/core/anim/transition-catalogue.ts: one template per transition
**      x option as PowerPoint wrote it -- the effect element of its choice
**      and, where PowerPoint falls back to another one for older readers,
**      the fallback's -- keyed by pptc's name (PowerPoint's menu name) and
**      option (its Effect Options label: for a moving transition the side
**      the new slide comes from); with the default option and duration
**      PowerPoint's menu gives a transition (DeckCraft's transition table,
**      `crates/model/src/anim.rs`, MIT OR Apache-2.0). An effect PowerPoint
**      refused or whose XML equals another one's is left out, as is a deck
**      PowerPoint did not reopen (reopen.json, when present);
**  -   test/fixtures/anim/transitions-oracle.json: the transition of every
**      generated slide, which the oracle test reads into pptc's flat form
**      and writes back.
**
**  Usage: node scripts/dev/trans-extract.mjs
*/

import { existsSync, readFileSync, readdirSync, writeFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import JSZip from "jszip"
import { DOMParser, XMLSerializer } from "@xmldom/xmldom"

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..")
const dir = path.join(root, "demo", "render", "trans-gen")

const kids = (el) => Array.from(el.childNodes).filter((n) => n.nodeType === 1)
const cap = (s) => s.charAt(0).toUpperCase() + s.slice(1)

/*  the side a moving transition comes from: it moves toward `dir` (one
    side or a corner of two, horizontal first), the new slide enters from
    the opposite side -- PowerPoint's Effect Options "From Right" is `l`  */
const FROM = { l: "right", r: "left", u: "bottom", d: "top" }
const SIDE = { l: "left", r: "right", u: "top", d: "bottom" }
const from = (d) => d.length === 2 ? `${FROM[d[1]]}${cap(FROM[d[0]])}` : FROM[d]

/*  the preset transitions of PowerPoint 2013 and their sides: `invX`
    flips the preset's own side (PowerPoint's enumeration names it)  */
const PRESETS = { airplane: [ "right", "left" ], crush: null, curtains: null, drape: [ "left", "right" ], fallOver: [ "left", "right" ],
    fracture: null, origami: [ "right", "left" ], pageCurlDouble: [ "doubleLeft", "doubleRight" ],
    pageCurlSingle: [ "singleLeft", "singleRight" ], peelOff: [ "left", "right" ], prestige: null, wind: [ "right", "left" ] }

/*  pptc's name and option of an effect element  */
const nameOf = (el) => {
    const a = (name, dflt = null) => el.getAttribute(name) || dflt
    const local = el.localName
    const orient = (d) => d === "vert" ? "vertical" : "horizontal"
    switch (el.nodeName) {
        case "p:fade": return [ "fade", a("thruBlk") === "1" ? "throughBlack" : "smoothly" ]
        case "p:cut": return [ "cut", a("thruBlk") === "1" ? "throughBlack" : "" ]
        case "p:push": return [ "push", from(a("dir", "l")) ]
        case "p:wipe": return [ "wipe", from(a("dir", "l")) ]
        case "p:cover": return [ "cover", from(a("dir", "l")) ]
        case "p:pull": return [ "uncover", from(a("dir", "l")) ]
        case "p:strips": return [ "strips", from(a("dir", "lu")) ]
        case "p:split": return [ "split", `${orient(a("orient", "horz"))}${a("dir", "out") === "in" ? "In" : "Out"}` ]
        case "p:randomBar": return [ "randomBars", orient(a("dir", "horz")) ]
        case "p:blinds": return [ "blinds", orient(a("dir", "horz")) ]
        case "p:checker": return [ "checkerboard", orient(a("dir", "horz")) ]
        case "p:comb": return [ "comb", orient(a("dir", "horz")) ]
        case "p14:doors": return [ "doors", orient(a("dir", "horz")) ]
        case "p14:window": return [ "window", orient(a("dir", "horz")) ]
        case "p:circle": return [ "shape", "circle" ]
        case "p:diamond": return [ "shape", "diamond" ]
        case "p:plus": return [ "shape", "plus" ]
        case "p:zoom": return [ "shape", a("dir", "out") === "in" ? "in" : "out" ]
        case "p:dissolve": return [ "dissolve", "" ]
        case "p:newsflash": return [ "zoom", "zoomAndRotate" ]
        case "p14:warp": return [ "zoom", a("dir", "out") === "in" ? "in" : "out" ]
        case "p:wedge": return [ "clock", "wedge" ]
        case "p:wheel": return a("spokes", "4") === "1" ? [ "clock", "clockwise" ] : [ "wheel", `spokes${a("spokes", "4")}` ]
        case "p14:wheelReverse": return [ "clock", "counterclockwise" ]
        case "p14:flash": return [ "flash", "" ]
        case "p14:honeycomb": return [ "honeycomb", "" ]
        case "p14:ripple": return [ "ripple", a("dir", "center") === "center" ? "center" : from(a("dir")) ]
        case "p14:glitter": return [ "glitter", `${a("pattern", "diamond") === "hexagon" ? "hexagons" : "diamonds"}${cap(SIDE[a("dir", "l")])}` ]
        case "p14:reveal": return [ "reveal", `${a("thruBlk") === "1" ? "throughBlack" : "smoothly"}${a("dir", "l") === "r" ? "Right" : "Left"}` ]
        case "p14:shred": return [ "shred", `${a("pattern") === "rectangle" ? "particles" : "strips"}${a("dir", "in") === "out" ? "Out" : "In"}` ]
        case "p14:flythrough": return [ "flyThrough", `${a("dir", "in") === "out" ? "out" : "in"}${a("hasBounce") === "1" ? "WithBounce" : ""}` ]
        case "p14:prism": {
            const type = a("isContent") === "1" ? a("isInverted") === "1" ? "orbit" : "rotate" : a("isInverted") === "1" ? "box" : "cube"
            return [ type, from(a("dir", "l")) ]
        }
        case "p14:vortex":
        case "p14:pan":
        case "p14:gallery":
        case "p14:conveyor":
        case "p14:switch":
        case "p14:flip": return [ local, from(a("dir", "l")) ]
        case "p14:ferris": return [ "ferrisWheel", from(a("dir", "l")) ]
        case "p159:morph": return [ "morph", { byObject: "object", byWord: "word", byChar: "char" }[a("option")] ]
        case "p15:prstTrans": {
            const prst = a("prst")
            const sides = PRESETS[prst]
            const type = prst.startsWith("pageCurl") ? "pageCurl" : prst
            return [ type, sides === null ? "" : sides[a("invX") === "1" ? 1 : 0] ]
        }
        default: return null
    }
}

/*  PowerPoint's menu: per transition its default option and duration (ms)
    -- DeckCraft's transition table, the options in pptc's names  */
const MENU = { morph: [ "object", 2000 ], fade: [ "smoothly", 700 ], push: [ "bottom", 1000 ], wipe: [ "left", 1000 ],
    split: [ "verticalOut", 1500 ], reveal: [ "smoothlyLeft", 2000 ], cut: [ "", 0 ], randomBars: [ "vertical", 1000 ],
    shape: [ "circle", 2000 ], uncover: [ "right", 1000 ], cover: [ "right", 1000 ], flash: [ "", 1000 ], fallOver: [ "left", 2000 ],
    drape: [ "left", 2000 ], curtains: [ "", 2000 ], wind: [ "left", 2000 ], prestige: [ "", 2000 ], fracture: [ "", 2000 ],
    crush: [ "", 2000 ], peelOff: [ "left", 1500 ], pageCurl: [ "doubleLeft", 1500 ], airplane: [ "left", 2000 ],
    origami: [ "left", 2000 ], dissolve: [ "", 1200 ], checkerboard: [ "horizontal", 1500 ], blinds: [ "vertical", 1600 ],
    clock: [ "clockwise", 2000 ], ripple: [ "center", 1400 ], honeycomb: [ "", 3000 ], glitter: [ "diamondsLeft", 2500 ],
    vortex: [ "right", 3000 ], shred: [ "stripsIn", 2000 ], switch: [ "right", 1250 ], flip: [ "right", 1250 ],
    gallery: [ "right", 1500 ], cube: [ "right", 1250 ], doors: [ "vertical", 1400 ], box: [ "right", 1250 ],
    comb: [ "horizontal", 1000 ], zoom: [ "in", 1000 ], pan: [ "bottom", 1000 ], ferrisWheel: [ "right", 2000 ],
    conveyor: [ "right", 2000 ], rotate: [ "right", 2000 ], window: [ "vertical", 1250 ], orbit: [ "right", 2000 ],
    flyThrough: [ "in", 1000 ], wheel: [ "spokes4", 2000 ], strips: [ "bottomRight", 1000 ] }

/*  the effect element of a slide's transition (in its choice), its
    fallback's, and the transition's XML as PowerPoint wrote it  */
const transitionOf = (xml) => {
    const doc = new DOMParser().parseFromString(xml, "text/xml")
    const node = kids(doc.documentElement).find((el) => el.nodeName === "p:transition"
        || (el.nodeName === "mc:AlternateContent" && el.getElementsByTagName("p:transition").length > 0))
    if (node === undefined)
        return null
    /*  the text exactly as PowerPoint wrote it: between the colour
        mapping and what follows the transition  */
    const at = xml.indexOf("</p:clrMapOvr>") + "</p:clrMapOvr>".length
    const text = xml.slice(at).replace(/(<p:timing|<p:extLst|<\/p:sld>)[\s\S]*$/, "")
    const effect = (t) => kids(t).find((k) => k.nodeName !== "p:sndAc" && k.nodeName !== "p:extLst") ?? null
    if (node.nodeName === "p:transition")
        return { text, effect: effect(node), fallback: undefined }
    const [ choice, fallback ] = kids(node)
    return { text, effect: effect(kids(choice)[0]), fallback: effect(kids(fallback)[0]) }
}
const serialize = (el) => el === null ? "" : new XMLSerializer().serializeToString(el).replace(/ xmlns:\w+="[^"]*"/g, "")

const reopened = existsSync(path.join(dir, "reopen.json")) ? JSON.parse(readFileSync(path.join(dir, "reopen.json"), "utf8")) : null
const catalogue = {}
const oracle = []
const skipped = []
for (const file of readdirSync(dir).filter((f) => /^gen-\d+\.pptx$/.test(f)).sort()) {
    const manifest = JSON.parse(readFileSync(path.join(dir, file.replace(/\.pptx$/, ".json")), "utf8"))
    if (reopened !== null && reopened[file] !== null && reopened[file] !== manifest.length) {
        skipped.push(`${file}: not reopened`)
        continue
    }
    const zip = await JSZip.loadAsync(readFileSync(path.join(dir, file)))
    for (const [ i, job ] of manifest.entries()) {
        const label = job.effect.replace(/^entry effect /, "")
        if (job.status.some((s) => s.startsWith("!"))) {
            skipped.push(`${label}: refused by PowerPoint`)
            continue
        }
        const xml = await zip.file(`ppt/slides/slide${i + 1}.xml`).async("string")
        const t = transitionOf(xml)
        const variant = job.duration !== undefined || job.after !== undefined || job.click !== undefined
        oracle.push({ name: `${file}#${i + 1} ${label}${variant ? ` ${JSON.stringify({ duration: job.duration, after: job.after,
            click: job.click })}` : ""}`, transition: t === null ? "" : t.text })
        if (variant || label === "none")
            continue
        const named = nameOf(t.effect)
        if (named === null) {
            skipped.push(`${label}: unknown effect ${t.effect.nodeName}`)
            continue
        }
        const [ type, option ] = named
        const effect = serialize(t.effect)
        const fallback = t.fallback === undefined ? null : serialize(t.fallback)
        catalogue[type] ??= {}
        const same = Object.entries(catalogue[type]).find(([ , o ]) => o.effect === effect)
        if (same !== undefined || catalogue[type][option] !== undefined) {
            skipped.push(`${label}: same XML as ${type} ${same?.[0] ?? option}`)
            continue
        }
        catalogue[type][option] = { effect, fallback: fallback === effect ? null : fallback }
    }
}

/*  the catalogue as TypeScript  */
const lines = [ "    none: { default: \"\", dur: 0, options: { \"\": { effect: \"\", fallback: null } } }," ]
let count = 1
for (const [ type, options ] of Object.entries(catalogue).sort(([ a ], [ b ]) => a.localeCompare(b))) {
    const menu = MENU[type]
    if (menu === undefined)
        throw new Error(`no menu entry for transition '${type}'`)
    const dflt = options[menu[0]] !== undefined ? menu[0] : Object.keys(options)[0]
    lines.push(`    ${type}: { default: ${JSON.stringify(dflt)}, dur: ${menu[1]}, options: {`)
    for (const [ option, t ] of Object.entries(options)) {
        lines.push(`        ${JSON.stringify(option)}: { effect: ${JSON.stringify(t.effect)}, fallback: ${JSON.stringify(t.fallback)} },`)
        count++
    }
    lines.push("    } },")
}
const ts = `/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/anim/transition-catalogue: the slide transitions pptc writes, as
**  PowerPoint itself wrote them -- GENERATED by scripts/dev/trans-extract.mjs
**  from the decks scripts/dev/trans-gen.mjs had PowerPoint create (one
**  slide per transition x option), do not edit. ${count} templates: per
**  transition (PowerPoint's menu name) and option (its Effect Options
**  label, "" for none) the effect element of the transition and the one
**  PowerPoint falls back to for older readers (null: the same); per
**  transition the default option and duration (ms) of PowerPoint's menu
**  (DeckCraft's transition table, MIT OR Apache-2.0).
*/

/**  one transition x option as PowerPoint writes it  */
export interface TransitionTemplate {
    /**  the effect element ("" for none), its namespace prefixes undeclared  */
    effect: string
    /**  the fallback's effect element, null when it is the same  */
    fallback: string | null
}

/**  a transition with its options, the default one and its duration  */
export interface TransitionEntry {
    default: string
    /**  the duration of PowerPoint's menu in ms  */
    dur: number
    options: Record<string, TransitionTemplate>
}

/**  the catalogue by transition name  */
export const TRANSITIONS: Record<string, TransitionEntry> = {
${lines.join("\n")}
}
`
writeFileSync(path.join(root, "src", "core", "anim", "transition-catalogue.ts"), ts)
writeFileSync(path.join(root, "test", "fixtures", "anim", "transitions-oracle.json"), JSON.stringify(oracle, null, 1) + "\n")
writeFileSync(path.join(dir, "skipped.json"), JSON.stringify(skipped, null, 1) + "\n")
console.log(`${count} templates (${Object.keys(catalogue).length + 1} transitions), ${oracle.length} oracle slides, ${skipped.length} skipped`)
