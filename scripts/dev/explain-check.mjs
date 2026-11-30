/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  dev/explain-check.mjs: the maintainer's check decks of anim.explain
**  (dev time), built by the built CLI (dst/pptc.mjs) on the neutral
**  fixture -- for a look in PowerPoint's slide show and a video export
**  (scripts/dev/video-check.mjs):
**
**  -   explain.pptx: one slide per feature -- show, hide and a paragraph
**      build with a wait; colour highlights and pulses; moves by offsets
**      and to places; a token along straight and elbow connectors and
**      back; an explainer a click on a button starts; automatic steps
**      only;
**  -   explainer-demo.pptx: ONE explainer built as the ppt skill
**      instructs (storyboard, named elements in the content area, glued
**      connectors, one anim.explain with notes per step) from a plain
**      concept: how an HTTP request passes the load balancer, the app
**      server and the database and the answer travels back.
**
**  Every slide's notes say what each click should show (the first
**  paragraph; the `[n]` paragraphs are what anim.explain writes). Run
**  `npm run build` first. Usage: node scripts/dev/explain-check.mjs <out-dir>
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
    console.error("usage: node scripts/dev/explain-check.mjs <out-dir>")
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
    console.log(`${name}: ${result.result.slideCount} slides, warnings ${JSON.stringify(result.warnings.map((w) => `${w.code} #${(w.slide?.index ?? -1) + 1} ${w.message}`))}`)
    return deck
}

/*  a labelled box  */
const box = (name, x, y, text, fill = "accent1", shape = "roundRect", w = 1.8, h = 0.9) =>
    ({ type: "shape", shape, name, frame: { x, y, w, h }, text, fill })

/*  a small round token  */
const token = (name, x, y, fill = "accent2") => ({ type: "shape", shape: "ellipse", name, frame: { x, y, w: 0.3, h: 0.3 }, fill })

/*  a glued connector with an arrow  */
const arrow = (name, from, to, route = "straight") => ({ type: "connector", name, from, to, route, endArrow: "triangle" })

/*  an explanation text, one paragraph per step  */
const text = (name, x, y, w, h, lines) => ({ type: "textbox", name, frame: { x, y, w, h }, text: lines.join("\n") })

/*  a slide on the Title Only layout with its check notes  */
const slide = (ref, title, notes) => ({ op: "slide.add", layout: "Title Only", ref, placeholders: { title: { text: title } }, notes })

/*  1. the features, one slide each  */
build("explain.pptx", [
    slide("s1", "show, hide, Absätze, wait", "PRÜFEN: Klick 1: Kasten A blendet ein, mit ihm Absatz 1 rechts. Klick 2: B blendet ein, "
        + "Absatz 2 rechts. Klick 3: der graue Hinweis blendet AUS, C blendet ein, Absatz 3; 1 s später (ohne Klick) blendet der "
        + "Stern ein. Endbild = statisches Bild: A, B, C, Stern, alle drei Absätze (der Hinweis liegt über nichts)."),
    { op: "el.add", slide: "$s1", elements: [ box("A", 0.5, 2, "A"), box("B", 0.5, 3.2, "B"), box("C", 0.5, 4.4, "C"),
        box("Hinweis", 2.8, 5.6, "Hinweis", "BFBFBF", "rect", 2, 0.6),
        { type: "shape", shape: "star5", name: "Stern", frame: { x: 2.8, y: 2, w: 0.9, h: 0.9 }, fill: "accent6" },
        text("Erklärung", 4.5, 2, 5, 2.2, [ "1. A kommt.", "2. B kommt.", "3. C kommt, der Hinweis geht." ]) ] },
    { op: "anim.explain", slide: "$s1", mode: "replace", steps: [
        { show: [ "A", { el: "Erklärung", paragraph: 0 } ], say: "A und der erste Absatz." },
        { show: [ "B", { el: "Erklärung", paragraph: 1 } ], say: "B und der zweite Absatz." },
        { hide: [ "Hinweis" ], show: [ "C", { el: "Erklärung", paragraph: 2 } ], say: "C, der Hinweis geht." },
        { show: [ "Stern" ], wait: 1, say: "Der Stern folgt von selbst." }
    ] },

    slide("s2", "highlight: Farbe und Puls", "PRÜFEN: alle drei Kästen sind blau. Klick 1: A wird rot (accent2) und BLEIBT rot. "
        + "Klick 2: B wird dunkelrot (C00000), A wird gleichzeitig wieder blau. Klick 3: C pulsiert einmal kurz (wird kurz größer "
        + "und blasser), B wird wieder blau. Klick 4: A pulsiert. Endbild: alle drei blau."),
    { op: "el.add", slide: "$s2", elements: [ box("A", 0.5, 2.5, "A"), box("B", 3.5, 2.5, "B"), box("C", 6.5, 2.5, "C") ] },
    { op: "anim.explain", slide: "$s2", mode: "replace", steps: [
        { highlight: { el: "A" }, say: "A hervorgehoben." },
        { highlight: { el: "B", color: "C00000" }, say: "B in Dunkelrot, A zurück." },
        { highlight: { el: "C", style: "pulse" }, say: "C pulsiert, B zurück." },
        { highlight: { el: "A", style: "pulse" } }
    ] },

    slide("s3", "move: um und nach", "PRÜFEN: der rote Punkt steht links oben im Inhaltsbereich. Klick 1: er gleitet 3\" nach rechts "
        + "(1 s). Klick 2: er gleitet 2\" nach unten. Klick 3: er gleitet an die Stelle x 1\", y 5\" (links unten) -- von dort, wo "
        + "er war, ohne Sprung. Klick 4: er blendet aus. Endbild = statisch: der Punkt links oben."),
    { op: "el.add", slide: "$s3", elements: [ token("Punkt", 1, 2), box("Ziel", 6.5, 4.6, "Ziel", "accent3") ] },
    { op: "anim.explain", slide: "$s3", mode: "replace", steps: [
        { move: { el: "Punkt", to: { dx: 3 } } },
        { move: { el: "Punkt", to: { dy: 2 } } },
        { move: { el: "Punkt", to: { x: 1, y: 5 } } },
        { hide: [ "Punkt" ] }
    ] },

    slide("s4", "along: gerade, gewinkelt", "PRÜFEN: der rote Punkt steht auf dem Start des Pfeils Eins->Zwei (rechte Kante "
        + "von Eins). Klick 1: er läuft den geraden Pfeil entlang bis an Zwei. Klick 2: er springt an die rechte Kante von Zwei "
        + "(quer durch Zwei) und läuft den Winkel nach rechts, dann hinunter an Drei. Klick 3: er läuft denselben Winkel zurück. "
        + "Klick 4: er läuft den senkrechten Winkel von der Unterkante Eins hinunter und nach rechts zu Vier."),
    { op: "el.add", slide: "$s4", elements: [ box("Eins", 0.5, 2, "Eins"), box("Zwei", 3.5, 2, "Zwei"), box("Drei", 7, 4, "Drei"),
        box("Vier", 3.5, 5.4, "Vier", "accent3"),
        arrow("Gerade", { el: "Eins", side: "right" }, { el: "Zwei", side: "left" }),
        arrow("Winkel", { el: "Zwei", side: "right" }, { el: "Drei", side: "top" }, "elbow"),
        arrow("Haken", { el: "Eins", side: "bottom" }, { el: "Vier", side: "left" }, "elbow"),
        token("Punkt", 2.15, 2.3) ] },
    { op: "anim.explain", slide: "$s4", mode: "replace", steps: [
        { move: { el: "Punkt", along: "Gerade" }, say: "Gerade." },
        { move: { el: "Punkt", along: "Winkel" }, say: "Winkel hin." },
        { move: { el: "Punkt", along: "Winkel", reverse: true }, say: "Winkel zurück." },
        { move: { el: "Punkt", along: "Haken" }, say: "Senkrecht hinunter, dann nach rechts." }
    ] },

    slide("s5", "Klick auf den Knopf", "PRÜFEN: Klick (irgendwo) 1: Kasten Haupt blendet ein. Ein Klick AUF den grünen Knopf \"Mehr\": "
        + "Detail blendet ein. Noch ein Klick auf den Knopf: Detail pulsiert. Im Film (ohne Klick auf den Knopf) bleibt Detail "
        + "unsichtbar. Notizen: [1] für die Hauptfolge, [Mehr 1], [Mehr 2] für den Knopf."),
    { op: "el.add", slide: "$s5", elements: [ box("Haupt", 0.5, 2.5, "Haupt"), box("Detail", 4, 2.5, "Detail", "accent4", "roundRect", 3, 1.5),
        box("Mehr", 7.8, 5.5, "Mehr", "accent3", "ellipse", 1.2, 0.8) ] },
    { op: "anim.explain", slide: "$s5", mode: "replace", steps: [ { show: [ "Haupt" ], say: "Die Hauptfolge." } ] },
    { op: "anim.explain", slide: "$s5", on: { click: "Mehr" }, mode: "replace", steps: [
        { show: [ "Detail" ], say: "Das Detail auf Klick." },
        { highlight: { el: "Detail", style: "pulse" }, say: "Noch einmal betont." }
    ] },

    slide("s6", "Ohne Klick (wait)", "PRÜFEN: ohne jeden Klick: 0,5 s nach Folienbeginn blendet Eins ein, 1 s danach Zwei, gleich "
        + "danach (0 s) wird Zwei rot und Eins gleitet 2\" nach rechts und 1,2\" nach unten; dann ist Schluss."),
    { op: "el.add", slide: "$s6", elements: [ box("Eins", 0.5, 2.5, "Eins"), box("Zwei", 4.5, 2.5, "Zwei") ] },
    { op: "anim.explain", slide: "$s6", mode: "replace", steps: [
        { show: [ "Eins" ], wait: 0.5 },
        { show: [ "Zwei" ], wait: 1 },
        { highlight: { el: "Zwei" }, move: { el: "Eins", to: { dx: 2, dy: 1.2 } }, wait: 0 }
    ] }
])

/*  2. the acceptance example, built as the skill instructs: the
    storyboard (confirmed with the user in a real run) --
    1. the browser sends the request to the load balancer;
    2. the load balancer passes it to a free app server;
    3. the app server asks the database;
    4. the answer travels back: database -> app server,
    5. -> load balancer, 6. -> browser, which shows the page.
    Named elements in the content area (x 0.5-9.5, y 1.75-6.7), glued
    connectors, the request token at the first connector's start, the
    explanation text one paragraph per step; then ONE anim.explain  */
const tiers = [ [ "Browser", "Browser" ], [ "Balancer", "Load Balancer" ], [ "App", "App-Server" ], [ "DB", "Datenbank" ] ]
build("explainer-demo.pptx", [
    { op: "slide.add", layout: "Title Only", ref: "d", placeholders: { title: { text: "Der Weg einer Web-Anfrage" } },
        notes: "PRÜFEN: Klick 1: der rote Punkt (die Anfrage) erscheint am Browser und läuft zum Load Balancer, der rot wird; unten "
            + "Satz 1. Klick 2: weiter zum App-Server (rot, der Load Balancer wird wieder blau), Satz 2. Klick 3: weiter zur Datenbank "
            + "(rot), Satz 3. Klick 4: zurück zum App-Server (rot), Satz 4; ohne Klick weiter zum Load Balancer (rot), dann zum "
            + "Browser, der pulsiert, und der Punkt blendet aus. Endbild = statisches Bild: alle vier Stufen, alle Pfeile, alle vier "
            + "Sätze; der Punkt (nur im statischen Bild) am Browser." },
    { op: "el.add", slide: "$d", elements: [
        ...tiers.map(([ name, label ], i) => box(name, 0.5 + i * 2.4, 2.2, label, "accent1", "roundRect", 1.8, 1)),
        arrow("Hin1", { el: "Browser", side: "right" }, { el: "Balancer", side: "left" }),
        arrow("Hin2", { el: "Balancer", side: "right" }, { el: "App", side: "left" }),
        arrow("Hin3", { el: "App", side: "right" }, { el: "DB", side: "left" }),
        text("Ablauf", 0.5, 3.9, 9, 2.4, [ "1. Der Browser schickt die Anfrage an den Load Balancer.",
            "2. Der Load Balancer gibt sie an einen freien App-Server weiter.",
            "3. Der App-Server fragt die Datenbank.",
            "4. Die Antwort läuft denselben Weg zurück; der Browser zeigt die Seite." ]),
        token("Anfrage", 2.15, 2.55)
    ] },
    { op: "anim.explain", slide: "$d", mode: "replace", steps: [
        { show: [ "Anfrage", { el: "Ablauf", paragraph: 0 } ], move: { el: "Anfrage", along: "Hin1" }, highlight: { el: "Balancer" },
            say: "Der Browser schickt die Anfrage an den Load Balancer -- er ist die einzige Adresse, die der Browser kennt." },
        { move: { el: "Anfrage", along: "Hin2" }, highlight: { el: "App" }, show: [ { el: "Ablauf", paragraph: 1 } ],
            say: "Der Load Balancer verteilt die Last: er gibt die Anfrage an einen freien App-Server." },
        { move: { el: "Anfrage", along: "Hin3" }, highlight: { el: "DB" }, show: [ { el: "Ablauf", paragraph: 2 } ],
            say: "Der App-Server braucht Daten und fragt die Datenbank." },
        { move: { el: "Anfrage", along: "Hin3", reverse: true }, highlight: { el: "App" }, show: [ { el: "Ablauf", paragraph: 3 } ],
            say: "Die Antwort läuft zurück: erst zum App-Server, der die Seite baut ..." },
        { move: { el: "Anfrage", along: "Hin2", reverse: true }, highlight: { el: "Balancer" }, wait: 0 },
        { move: { el: "Anfrage", along: "Hin1", reverse: true }, highlight: { el: "Browser", style: "pulse" }, wait: 0 },
        { hide: [ "Anfrage" ], wait: 0, say: "... und über den Load Balancer zum Browser, der sie anzeigt." }
    ] }
])
