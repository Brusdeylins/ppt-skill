/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  dev/anim-check.mjs: the maintainer's check decks of the animation ops
**  (dev time), built by the built CLI (dst/pptc.mjs) on the neutral
**  fixture -- for a look in PowerPoint's slide show and a video export:
**
**  -   anim-effects.pptx: entrance, emphasis, exit and motion-path
**      effects, starts (click, with, after), delays, durations, repeat,
**      rewind, auto-reverse, colour and amount;
**  -   anim-builds.pptx: a paragraph build, a paragraph range, chart
**      series and category builds, a group's child, a glued connector;
**  -   anim-triggers.pptx: an interactive sequence on a button, and pptc's
**      effects appended to a timeline PowerPoint wrote (taken from the
**      oracle fixture).
**
**  Every slide's notes say what each click should show. Run `npm run
**  build` first. Usage: node scripts/dev/anim-check.mjs <out-dir>
*/

import { mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs"
import { spawnSync } from "node:child_process"
import path from "node:path"
import { fileURLToPath } from "node:url"
import JSZip from "jszip"

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..")
const cli = path.join(root, "dst", "pptc.mjs")
const template = path.join(root, "test", "fixtures", "neutral-template.pptx")
const out = process.argv[2]
if (out === undefined) {
    console.error("usage: node scripts/dev/anim-check.mjs <out-dir>")
    process.exit(1)
}
mkdirSync(out, { recursive: true })

/*  run the CLI, fail on an envelope that is not ok  */
const pptc = (...args) => {
    const res = spawnSync(process.execPath, [ cli, ...args ], { encoding: "utf8" })
    const envelope = JSON.parse(res.stdout)
    if (envelope.ok !== true) {
        console.error(`pptc ${args.slice(0, 2).join(" ")} failed:\n${res.stdout}`)
        process.exit(1)
    }
    return envelope
}

/*  a fresh deck with one ops document applied  */
const build = (name, ops) => {
    const deck = path.join(out, name)
    rmSync(deck, { force: true })
    pptc("new", deck, "--template", template)
    const file = path.join(out, `${name}.ops.json`)
    writeFileSync(file, JSON.stringify({ ops }, null, 2))
    const result = pptc("apply", deck, "--ops", `@${file}`)
    rmSync(file)
    pptc("verify", deck, "--strict")
    console.log(`${name}: ${result.result.slideCount} slides, warnings ${JSON.stringify(result.warnings.map((w) => w.code))}`)
    return deck
}

/*  a labelled box  */
const box = (name, x, y, text, shape = "roundRect", fill = "accent1") =>
    ({ type: "shape", shape, name, frame: { x, y, w: 2.2, h: 1 }, text, fill })

/*  a caption textbox (the slide's heading; the DEFAULT layout has none)  */
const caption = (text) => ({ type: "textbox", name: "Überschrift", frame: { x: 0.6, y: 0.4, w: 12, h: 0.8 },
    text: [ { runs: [ { text, bold: true, size: 28 } ] } ] })

/*  1. effects  */
build("anim-effects.pptx", [
    { op: "slide.add", layout: "DEFAULT", ref: "e", notes: "Klick 1: A blendet ein (fade). Klick 2: B fliegt von links ein, C wischt "
        + "gleichzeitig von unten (with), danach D (after, split). Klick 3: E zoomt (fadeZoom), 0,5 s später F (with, delay 0.5, "
        + "ascend = Float In, 1 s)." },
    { op: "el.add", slide: "$e", elements: [ caption("Eingang (entrance)"),
        box("A", 0.8, 2, "A fade"), box("B", 3.4, 2, "B fly left"), box("C", 6, 2, "C wipe bottom"), box("D", 8.6, 2, "D split"),
        box("E", 0.8, 4.5, "E fadeZoom"), box("F", 3.4, 4.5, "F ascend") ] },
    { op: "anim.set", slide: "$e", mode: "append", steps: [
        { target: "A", type: "entrance", effect: "fade" },
        { target: "B", type: "entrance", effect: "fly", dir: "left" },
        { target: "C", type: "entrance", effect: "wipe", dir: "bottom", start: "with" },
        { target: "D", type: "entrance", effect: "split", start: "after" },
        { target: "E", type: "entrance", effect: "fadeZoom" },
        { target: "F", type: "entrance", effect: "ascend", start: "with", delay: 0.5, duration: 1 } ] },

    { op: "slide.add", layout: "DEFAULT", ref: "m", notes: "Alle Kästen sind sichtbar. Klick 1: G wächst auf 120 % und zurück "
        + "(growShrink, autoReverse). Klick 2: H dreht sich um 90 Grad. Klick 3: I färbt sich in accent2 (changeFillColor). "
        + "Klick 4: J wippt zweimal (teeter, repeat 2). Klick 5: der Hinweis unten rechts verschwindet (exit fade) -- er liegt "
        + "über keinem Text. Klick 6: K fliegt nach rechts hinaus und kehrt zurück (exit fly right, rewind)." },
    { op: "el.add", slide: "$m", elements: [ caption("Betonung und Ausgang (emphasis, exit)"),
        box("G", 0.8, 2, "G growShrink"), box("H", 3.4, 2, "H spin 90"), box("I", 6, 2, "I fill accent2"), box("J", 8.6, 2, "J teeter"),
        box("K", 0.8, 4.5, "K fly out, rewind"),
        { type: "textbox", name: "Hinweis", frame: { x: 9.5, y: 5.6, w: 3, h: 0.6 }, text: "Hinweis: verschwindet", fill: "FFF2CC" } ] },
    { op: "anim.set", slide: "$m", mode: "append", steps: [
        { target: "G", type: "emphasis", effect: "growShrink", amount: 120, autoReverse: true, duration: 1 },
        { target: "H", type: "emphasis", effect: "spin", amount: 90 },
        { target: "I", type: "emphasis", effect: "changeFillColor", color: "accent2" },
        { target: "J", type: "emphasis", effect: "teeter", repeat: 2 },
        { target: "Hinweis", type: "exit", effect: "fade" },
        { target: "K", type: "exit", effect: "fly", dir: "right", rewind: true } ] },

    { op: "slide.add", layout: "DEFAULT", ref: "p", notes: "Klick 1: P bewegt sich eine Viertel-Folienbreite nach rechts "
        + "(lineRight, eigener Pfad). Klick 2: Q läuft einen Kreis (circle), zweimal (repeat 2). Klick 3: R folgt einem Bogen "
        + "nach unten (arcDown), mit S gleichzeitig nach links (lineLeft)." },
    { op: "el.add", slide: "$p", elements: [ caption("Bewegungspfade (path)"),
        box("P", 0.8, 2, "P lineRight", "ellipse"), box("Q", 5, 2.5, "Q circle", "ellipse"), box("R", 0.8, 4.5, "R arcDown", "ellipse"),
        box("S", 9, 4.5, "S lineLeft", "ellipse") ] },
    { op: "anim.set", slide: "$p", mode: "append", steps: [
        { target: "P", type: "path", effect: "lineRight", path: "M 0 0 L 0.25 0 E" },
        { target: "Q", type: "path", effect: "circle", repeat: 2 },
        { target: "R", type: "path", effect: "arcDown" },
        { target: "S", type: "path", effect: "lineLeft", start: "with" } ] }
])

/*  2. builds  */
build("anim-builds.pptx", [
    { op: "slide.add", layout: "DEFAULT", ref: "t", notes: "Die Textbox ist leer bis auf ihren Rahmen. Klick 1-4: je ein Absatz "
        + "wischt von links herein (paragraph each). Klick 5: Absätze 2 und 3 werden gemeinsam blau (changeFontColor auf "
        + "paragraph [1, 2])." },
    { op: "el.add", slide: "$t", elements: [ caption("Absatz für Absatz"),
        { type: "textbox", name: "Liste", frame: { x: 0.8, y: 1.8, w: 8, h: 3.5 }, border: "A6A6A6",
            text: "Erstens: das Problem\nZweitens: die Ursache\nDrittens: die Lösung\nViertens: der Nutzen" } ] },
    { op: "anim.set", slide: "$t", mode: "append", steps: [
        { target: { el: "Liste", paragraph: "each" }, type: "entrance", effect: "wipe", dir: "left" },
        { target: { el: "Liste", paragraph: [ 1, 2 ] }, type: "emphasis", effect: "changeFontColor", color: "accent1" } ] },

    { op: "slide.add", layout: "DEFAULT", ref: "c", notes: "Achsen und Legende sind sichtbar. Klick 1: Reihe \"2025\" wischt von "
        + "unten herein. Klick 2: Reihe \"2026\". Rechtes Diagramm: Klick 3: Kategorie \"Nord\" blendet ein, Klick 4: \"Süd\"." },
    { op: "el.add", slide: "$c", elements: [ caption("Diagramm nach Reihen und Kategorien"),
        { type: "chart", name: "Reihen", frame: { x: 0.6, y: 1.6, w: 6, h: 4.5 }, data: { type: "column", categories: [ "Q1", "Q2", "Q3" ],
            series: [ { name: "2025", values: [ 3, 4, 5 ] }, { name: "2026", values: [ 4, 6, 7 ] } ], legend: "bottom" } },
        { type: "chart", name: "Kategorien", frame: { x: 6.9, y: 1.6, w: 6, h: 4.5 }, data: { type: "bar", categories: [ "Nord", "Süd" ],
            series: [ { name: "Umsatz", values: [ 7, 5 ] } ] } } ] },
    { op: "anim.set", slide: "$c", mode: "append", steps: [
        { target: { el: "Reihen", series: 0 }, type: "entrance", effect: "wipe", dir: "bottom" },
        { target: { el: "Reihen", series: 1 }, type: "entrance", effect: "wipe", dir: "bottom" },
        { target: { el: "Kategorien", category: 0 }, type: "entrance", effect: "fade" },
        { target: { el: "Kategorien", category: 1 }, type: "entrance", effect: "fade" } ] },

    { op: "slide.add", layout: "DEFAULT", ref: "g", notes: "Der Prozess als Kästen mit verklebten Verbindern. Klick 1: \"Eingang\" "
        + "blendet ein. Klick 2: der Pfeil wischt von links nach rechts, danach (after) \"Prüfung\". Klick 3: \"Ausgang\" wächst "
        + "kurz (growShrink 115 %, autoReverse) -- \"Ausgang\" ist ein Kind der Gruppe \"Ende\" (Gruppen-Pfad). PRÜFEN: spielt "
        + "PowerPoint den Effekt auf dem Gruppenkind?" },
    { op: "el.add", slide: "$g", elements: [ caption("Prozess: Verbinder und Gruppenkind"),
        box("Eingang", 0.8, 3, "Eingang"), box("Prüfung", 5, 3, "Prüfung"),
        { type: "connector", name: "Pfeil", from: { el: "Eingang", side: "right" }, to: { el: "Prüfung", side: "left" }, endArrow: "triangle",
            widthPt: 2 } ] }
])

/*  the group of slide 3 of the builds deck, crafted as PowerPoint groups
    shapes (el.add makes no groups), then animated by path  */
{
    const deck = path.join(out, "anim-builds.pptx")
    const state = pptc("state", deck, "--level", "summary")
    const part = `ppt/slides/slide${state.result.slides.length}.xml`
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const xml = await zip.file(part).async("string")
    const emu = (inch) => Math.round(inch * 914400)
    const sp = (id, name, x, text) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>`
        + `<a:xfrm><a:off x="${emu(x)}" y="${emu(3)}"/><a:ext cx="${emu(2.2)}" cy="${emu(1)}"/></a:xfrm><a:prstGeom prst="roundRect">`
        + "<a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val=\"accent2\"/></a:solidFill></p:spPr><p:txBody><a:bodyPr anchor=\"ctr\"/>"
        + `<a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="de-DE"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
    const group = "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"900\" name=\"Ende\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>"
        + `<a:off x="${emu(8.6)}" y="${emu(3)}"/><a:ext cx="${emu(4.4)}" cy="${emu(1)}"/><a:chOff x="${emu(8.6)}" y="${emu(3)}"/>`
        + `<a:chExt cx="${emu(4.4)}" cy="${emu(1)}"/></a:xfrm></p:grpSpPr>${sp(901, "Ausgang", 8.6, "Ausgang")}`
        + `${sp(902, "Archiv", 10.8, "Archiv")}</p:grpSp>`
    zip.file(part, xml.replace("</p:spTree>", `${group}</p:spTree>`))
    writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
    const file = path.join(out, "group.ops.json")
    writeFileSync(file, JSON.stringify({ ops: [ { op: "anim.set", slide: `index:${state.result.slides.length - 1}`, mode: "append", steps: [
        { target: "Eingang", type: "entrance", effect: "fade" },
        { target: "Pfeil", type: "entrance", effect: "wipe", dir: "left" },
        { target: "Prüfung", type: "entrance", effect: "fade", start: "after" },
        { target: [ "Ende", "Ausgang" ], type: "emphasis", effect: "growShrink", amount: 115, autoReverse: true, duration: 1 } ] } ] }))
    pptc("apply", deck, "--ops", `@${file}`)
    rmSync(file)
    pptc("verify", deck, "--strict")
}

/*  3. triggers and a timeline PowerPoint wrote  */
{
    const deck = build("anim-triggers.pptx", [
        { op: "slide.add", layout: "DEFAULT", ref: "t", notes: "Hauptsequenz: Klick 1: \"Frage\" blendet ein. Auslöser: ein Klick "
            + "AUF den Knopf \"Antwort zeigen\" blendet die Antwort ein; ein zweiter Klick auf den Knopf lässt sie kurz wachsen. "
            + "Ein Klick daneben spielt nur die Hauptsequenz weiter." },
        { op: "el.add", slide: "$t", elements: [ caption("Interaktiver Auslöser (trigger)"),
            box("Frage", 0.8, 2, "Warum?"), box("Knopf", 0.8, 4.5, "Antwort zeigen", "ellipse", "accent2"),
            { type: "textbox", name: "Antwort", frame: { x: 4, y: 2, w: 6, h: 1.2 }, text: "Weil die Ursache vorher sichtbar war.",
                fill: "E2EFDA" } ] },
        { op: "anim.add", slide: "$t", target: "Frage", type: "entrance", effect: "fade" },
        { op: "anim.add", slide: "$t", on: { click: "Knopf" }, target: "Antwort", type: "entrance", effect: "fade" },
        { op: "anim.add", slide: "$t", on: { click: "Knopf" }, target: "Antwort", type: "emphasis", effect: "growShrink", amount: 110,
            autoReverse: true },
        { op: "slide.add", layout: "DEFAULT", ref: "f", notes: "Die Zeitachse von \"Alt\" schrieb PowerPoint selbst (Fly In von "
            + "links, Klick 1). pptc hängt an: Klick 2: \"Neu\" blendet ein, gleichzeitig (with) wächst \"Alt\". Die Effekte von "
            + "PowerPoint bleiben Byte für Byte." },
        { op: "el.add", slide: "$f", elements: [ caption("Angehängt an eine PowerPoint-Zeitachse"), box("Alt", 0.8, 2.5, "Alt"),
            box("Neu", 4, 2.5, "Neu") ] }
    ])
    /*  the second slide gets a timing PowerPoint wrote (the oracle's fly
        in from the left) on "Alt", then pptc appends  */
    const oracle = JSON.parse(readFileSync(path.join(root, "test", "fixtures", "anim", "oracle.json"), "utf8"))
    const fly = oracle.find((o) => o.name.endsWith("fly left"))
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const xml = await zip.file("ppt/slides/slide2.xml").async("string")
    const id = /<p:cNvPr id="(\d+)" name="Alt-/.exec(xml)[1]
    zip.file("ppt/slides/slide2.xml", xml.replace("</p:clrMapOvr>", `</p:clrMapOvr>${fly.timing.replace(/spid="2"/g, `spid="${id}"`)}`))
    writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
    pptc("verify", deck, "--strict")
    pptc("apply", deck, "-e", JSON.stringify({ op: "anim.set", slide: "index:1", mode: "append", steps: [
        { target: "Neu", type: "entrance", effect: "fade" },
        { target: "Alt", type: "emphasis", effect: "growShrink", amount: 110, start: "with" } ] }))
    pptc("verify", deck, "--strict")
}
console.log(`check decks in ${out}`)
