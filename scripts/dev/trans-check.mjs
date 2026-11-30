/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  dev/trans-check.mjs: the maintainer's check decks of the transitions
**  and of Morph (dev time), built by the built CLI (dst/pptc.mjs) on the
**  neutral fixture -- for a look in PowerPoint's slide show and a video
**  export (scripts/dev/video-check.mjs):
**
**  -   transitions.pptx: fade, push from the left and from the right, a
**      wipe, cover, split, one slide advancing after 2 s without a click,
**      one transition removed again, a slide.morph by word;
**  -   morph.pptx: a slide.morph series -- boxes re-arranged into a row,
**      resized and recoloured, a `!!` pair of two differently named
**      shapes (a circle that becomes a square), a text morphing by word,
**      one element deliberately without partner (it fades in), a zoom
**      into one box.
**
**  Every slide's notes say what the transition into it should show. Run
**  `npm run build` first. Usage: node scripts/dev/trans-check.mjs <out-dir>
*/

import { mkdirSync, rmSync, writeFileSync } from "node:fs"
import { spawnSync } from "node:child_process"
import path from "node:path"
import { fileURLToPath } from "node:url"

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..")
const cli = path.join(root, "dst", "pptc.mjs")
const template = path.join(root, "test", "fixtures", "neutral-template.pptx")
const out = process.argv[2]
if (out === undefined) {
    console.error("usage: node scripts/dev/trans-check.mjs <out-dir>")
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
    for (const m of result.result.morph ?? [])
        console.log(`  morph #${m.index + 1} (${m.by}): ${m.pairs.map((p) => `${p.from}->${p.to} [${p.match}]`).join(", ")}; `
            + `out: ${m.fadeOut.join(", ") || "-"}; in: ${m.fadeIn.join(", ") || "-"}`)
    return deck
}

/*  a labelled box  */
const box = (name, x, y, text, fill = "accent1", shape = "roundRect", w = 2.2, h = 1) =>
    ({ type: "shape", shape, name, frame: { x, y, w, h }, text, fill })

/*  a caption textbox (the slide's heading; the DEFAULT layout has none)  */
const caption = (text) => ({ type: "textbox", name: "Überschrift", frame: { x: 0.6, y: 0.4, w: 12, h: 0.8 },
    text: [ { runs: [ { text, bold: true, size: 28 } ] } ] })

/*  a slide of the transition deck: its caption, a big number, notes  */
const slide = (ref, n, title, transition, notes) => [
    { op: "slide.add", layout: "DEFAULT", ref, notes, ...transition !== undefined && { transition } },
    { op: "el.add", slide: `$${ref}`, elements: [ caption(title),
        box(`Nummer${n}`, 4.5, 2.5, String(n), [ "accent1", "accent2", "accent3", "accent4", "accent5", "accent6" ][n % 6], "rect", 4, 3) ] }
]

/*  1. transitions  */
build("transitions.pptx", [
    ...slide("s1", 1, "Ohne Übergang", undefined, "Folie 1 erscheint ohne Übergang (Start)."),
    ...slide("s2", 2, "Verblassen (fade)", { type: "fade" }, "Übergang in Folie 2: weiches Überblenden (Verblassen, 0,7 s)."),
    ...slide("s3", 3, "Schieben von links (push left)", { type: "push", dir: "left" },
        "Übergang in Folie 3: die neue Folie schiebt die alte von LINKS kommend nach rechts hinaus (1 s)."),
    ...slide("s4", 4, "Schieben von rechts, 2 s (push right)", { type: "push", dir: "right", duration: 2 },
        "Übergang in Folie 4: die neue Folie schiebt von RECHTS herein, langsam (2 s)."),
    ...slide("s5", 5, "Wischen von oben (wipe top)", { type: "wipe", dir: "top" },
        "Übergang in Folie 5: Wischen, die neue Folie wird von OBEN nach unten aufgedeckt."),
    ...slide("s6", 6, "Automatisch nach 2 s (cover bottom)", { type: "cover", dir: "bottom", advance: { click: false, after: 2 } },
        "Übergang in Folie 6: Aufdecken (Cover) von UNTEN. Diese Folie geht nach 2 s OHNE Klick weiter zu Folie 7."),
    ...slide("s7", 7, "Teilen (split verticalOut)", { type: "split", dir: "verticalOut" },
        "Übergang in Folie 7 (automatisch nach 2 s): Teilen, die neue Folie öffnet sich von der senkrechten Mitte nach außen."),
    ...slide("s8", 8, "Kein Übergang mehr", { type: "vortex" }, "Folie 8: der Wirbel wurde wieder entfernt -- sie erscheint OHNE "
        + "Übergang (schlagartig)."),
    { op: "slide.fill", slide: "$s8", transition: "none" },
    /*  a shape whose text changes morphs only as a `!!` pair  */
    { op: "el.set", slide: "$s8", name: "Überschrift", rename: "!!Titel" },
    { op: "el.set", slide: "$s8", name: "Nummer8", rename: "!!Zahl" },
    { op: "slide.morph", from: "$s8", ref: "s9", by: "word", changes: [
        { op: "el.set", name: "!!Titel", text: [ { runs: [ { text: "Übergang mehr: Morph nach Wörtern", bold: true, size: 28 } ] } ] },
        { op: "el.set", name: "!!Zahl", text: "9", frame: { x: 8, y: 3.5, w: 3, h: 2.5 }, fill: "accent2" }
    ] },
    { op: "slide.fill", slide: "$s9", notes: "Übergang in Folie 9: Morph nach Wörtern (1 s) -- das Rechteck gleitet nach rechts unten, "
        + "wird kleiner und orange, die Ziffer wird zu \"9\"; in der Überschrift gleiten \"Übergang\" und \"mehr\" an ihren neuen "
        + "Platz, \"Kein\" blendet aus, \"Morph nach Wörtern\" ein." }
])

/*  2. Morph series  */
const words = (text) => ({ type: "textbox", name: "Satz", frame: { x: 0.8, y: 6, w: 11.5, h: 0.8 },
    text: [ { runs: [ { text, size: 24 } ] } ] })
build("morph.pptx", [
    { op: "slide.add", layout: "DEFAULT", ref: "m1", notes: "Ausgangszustand: drei Kästen A, B, C übereinander links, ein Kreis "
        + "\"Kreis\" rechts oben, ein Hinweis unten rechts, ein Satz unten." },
    { op: "el.add", slide: "$m1", elements: [ caption("Morph-Serie"),
        box("A", 0.8, 1.6, "A"), box("B", 0.8, 2.9, "B", "accent2"), box("C", 0.8, 4.2, "C", "accent3"),
        { type: "shape", shape: "ellipse", name: "Kreis", frame: { x: 10.5, y: 1.4, w: 1.5, h: 1.5 }, fill: "accent4" },
        { type: "textbox", name: "Hinweis", frame: { x: 9, y: 4.5, w: 3.5, h: 0.8 }, text: "Hinweis (verschwindet)" },
        words("erst planen dann bauen dann prüfen") ] },
    /*  the circle and the square carry other names: a `!!` pair; the
        sentence changes its text: a `!!` pair too  */
    { op: "el.set", slide: "$m1", name: "Kreis", rename: "!!Form" },
    { op: "el.set", slide: "$m1", name: "Satz", rename: "!!Satz" },
    { op: "slide.morph", from: "$m1", ref: "m2", by: "word", changes: [
        { op: "el.set", name: "A", frame: { x: 0.8, y: 3, w: 3, h: 1.4 } },
        { op: "el.set", name: "B", frame: { x: 4.6, y: 3, w: 3, h: 1.4 }, fill: "accent5" },
        { op: "el.set", name: "C", frame: { x: 8.4, y: 3, w: 3, h: 1.4 }, fill: "accent6" },
        { op: "el.rm", name: "!!Form" },
        { op: "el.add", elements: [ { type: "shape", shape: "rect", name: "!!Form", frame: { x: 5.5, y: 1.4, w: 2.2, h: 1.2 },
            fill: "accent1" } ] },
        { op: "el.rm", name: "Hinweis" },
        { op: "el.add", elements: [ { type: "shape", shape: "star5", name: "Neu", frame: { x: 11, y: 5, w: 1, h: 1 }, fill: "accent2" } ] },
        { op: "el.set", name: "!!Satz", text: [ { runs: [ { text: "erst planen dann prüfen dann bauen", size: 24 } ] } ] }
    ] },
    { op: "slide.fill", slide: "$m2", notes: "Morph (Wörter, 1 s) aus Folie 1: A, B, C gleiten in eine Reihe und werden breiter, B und C "
        + "wechseln die Farbe; der Kreis \"!!Form\" wird zum Rechteck (!!-Paar, obwohl ein anderes Element); der Hinweis blendet "
        + "aus; der Stern \"Neu\" hat KEINEN Partner und blendet ein; im Satz tauschen \"bauen\" und \"prüfen\" die Plätze." },
    { op: "slide.morph", from: "$m2", ref: "m3", duration: 1.5, changes: [
        { op: "el.set", name: "B", frame: { x: 1.5, y: 1.3, w: 10.3, h: 4.6 }, zOrder: "front" },
        { op: "el.set", name: "A", frame: { x: 0.2, y: 6.6, w: 0.6, h: 0.3 } },
        { op: "el.set", name: "C", frame: { x: 12.4, y: 6.6, w: 0.6, h: 0.3 } }
    ] },
    { op: "slide.fill", slide: "$m3", notes: "Morph (Objekte, 1,5 s) aus Folie 2: Zoom -- B wächst fast auf die ganze Folie, A und C "
        + "schrumpfen in die unteren Ecken; Stern, Form und Satz bleiben stehen." },
    { op: "slide.morph", from: "$m1", ref: "m4", changes: [] },
    { op: "slide.move", slide: "$m4", to: 3 },
    { op: "slide.fill", slide: "$m4", notes: "Morph (Objekte, 1 s) zurück zum Ausgangszustand aus Folie 3: B schrumpft zurück, A, B, C "
        + "stehen wieder übereinander, der Kreis kommt zurück, der Hinweis blendet ein, der Stern aus." }
])
console.log(`check decks in ${out}`)
