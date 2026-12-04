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
**      only; packets sent along straight, elbow and curved connectors
**      (ring, pulse, none; highlights on arrival); a button's sends with
**      a ring of its own; dim and undim; show and hide items with
**      effects of their own (load bars wiping in); smooth and linear
**      motion side by side; a move along a curved connector;
**  -   explainer-demo.pptx: ONE explainer built as the ppt skill
**      instructs (storyboard, named elements in the content area, glued
**      connectors, one anim.explain with notes per step) in its DESIGN
**      style: how an HTTP request passes the load balancer, an app
**      server and the database and the answer travels back -- a browser
**      window with its URL, three app servers with load bars (the chosen
**      one checked, the others dimmed), a database with rows (the hit
**      row lights up), one labelled packet per hop (GET /produkt/42,
**      SELECT ... id = 42, 1 Zeile, 200 OK; the Internet hop curved), a
**      page that builds up and a timeline of bars wiping in.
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

/*  a packet: a pill with what it carries, 11 pt (12 pt and 0.4" high
    with `big`), padded  */
const pill = (name, x, y, text, w = 1.35, big = false) =>
    ({ type: "shape", shape: "roundRect", name, frame: { x, y, w, h: big ? 0.4 : 0.36 }, text: [ { text, bold: true } ], fill: "accent2",
        fontSize: big ? 12 : 11, fontColor: "FFFFFF", margin: [ 0.1, 0.03, 0.1, 0.03 ] })

/*  a bar: a load, a stretch of time  */
const bar = (name, x, y, w, h, fill, text) =>
    ({ type: "shape", shape: "rect", name, frame: { x, y, w, h }, fill, ...text !== undefined && { text, fontSize: 12, fontColor: "FFFFFF" } })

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
    ] },

    slide("s7", "send entlang Pfeilen", "PRÜFEN: im Normalbild stehen die drei roten Pillen als Beschriftung an ihren "
        + "Pfeilen. Im Film sind sie zu Beginn unsichtbar. Klick 1: \"Anfrage\" zoomt am Start des geraden Pfeils (rechte Kante A) auf, "
        + "gleitet weich (langsam an, langsam aus) an B, zoomt dort zusammen; ein Ring erscheint in der Mitte von B, wächst und "
        + "verblasst erst in der zweiten Hälfte (0,6 s, kräftige 3-pt-Linie); B wird dabei (bei der Ankunft, nicht beim Klick) rot. Klick 2: \"Abfrage\" läuft den Winkel von B "
        + "hinunter zu C; C pulsiert bei der Ankunft (kein Ring); B wird beim Klick wieder blau. Klick 3: \"Antwort\" läuft den Bogen "
        + "von C zurück zu A (umgekehrt), ohne Ring, ohne Puls. Klick 4: \"Anfrage\" noch einmal, jetzt LINEAR (gleichmäßig), Ring "
        + "an B. Kein Sprung beim Auftauchen: jede Pille erscheint direkt am Pfeilanfang, nicht an ihrem Platz."),
    { op: "el.add", slide: "$s7", elements: [ box("A", 0.5, 2.2, "A"), box("B", 4.5, 2.2, "B"), box("C", 7.5, 4.6, "C"),
        arrow("Gerade", { el: "A", side: "right" }, { el: "B", side: "left" }),
        arrow("Winkel", { el: "B", side: "right" }, { el: "C", side: "top" }, "elbow"),
        arrow("Bogen", { el: "A", side: "bottom" }, { el: "C", side: "left" }, "curved"),
        pill("Anfrage", 2.55, 1.95, "Anfrage", 1.0), pill("Abfrage", 6.6, 2.2, "Abfrage", 1.0), pill("Antwort", 3.0, 4.8, "Antwort", 1.0) ] },
    { op: "anim.explain", slide: "$s7", mode: "replace", steps: [
        { send: { el: "Anfrage", along: "Gerade" }, highlight: { el: "B" }, say: "Gerade, Ring an B, B rot bei Ankunft." },
        { send: { el: "Abfrage", along: "Winkel", arrive: "pulse" }, say: "Gewinkelt, C pulsiert." },
        { send: { el: "Antwort", along: "Bogen", reverse: true, arrive: "none" }, say: "Gebogen zurück, ohne Ankunft." },
        { send: { el: "Anfrage", along: "Gerade", ease: "linear" }, say: "Noch einmal, gleichmäßig." }
    ] },

    slide("s8", "send auf Knopfdruck", "PRÜFEN: Klick (irgendwo): nichts außer dem Kasten Start, der einblendet. Ein Klick AUF "
        + "den grünen Knopf \"Los\": die Pille \"Paket\" läuft von Quelle zu Ziel, Ring an Ziel. Noch ein Klick auf den Knopf: sie "
        + "läuft zurück, Ring an Quelle. Rechts außerhalb der Folie liegt der Ring-Helfer des Knopfs (PptcRipple Los) -- in der "
        + "Normalansicht nur beim Herauszoomen sichtbar, nie in der Bildschirmpräsentation, im Druck, im PDF."),
    { op: "el.add", slide: "$s8", elements: [ box("Start", 0.5, 4.6, "Start"), box("Quelle", 0.5, 2.2, "Quelle"),
        box("Ziel", 5.5, 2.2, "Ziel"), arrow("Weg", { el: "Quelle", side: "right" }, { el: "Ziel", side: "left" }),
        pill("Paket", 2.75, 1.95, "Paket", 1.0), box("Los", 7.8, 5.5, "Los", "accent3", "ellipse", 1.2, 0.8) ] },
    { op: "anim.explain", slide: "$s8", mode: "replace", steps: [ { show: [ "Start" ] } ] },
    { op: "anim.explain", slide: "$s8", on: { click: "Los" }, mode: "replace", steps: [
        { send: { el: "Paket", along: "Weg" }, say: "Hin." },
        { send: { el: "Paket", along: "Weg", reverse: true }, say: "Zurück." }
    ] },

    slide("s9", "dim / undim", "PRÜFEN: drei blaue Kästen. Klick 1: Zwei und Drei werden blass (60 % transparent), Eins bleibt "
        + "kräftig. Klick 2: Zwei wird wieder kräftig, Eins blass. Klick 3: alle wieder kräftig. Endbild = statisch: alle kräftig."),
    { op: "el.add", slide: "$s9", elements: [ box("Eins", 0.5, 2.5, "Eins"), box("Zwei", 3.5, 2.5, "Zwei"), box("Drei", 6.5, 2.5, "Drei") ] },
    { op: "anim.explain", slide: "$s9", mode: "replace", steps: [
        { dim: [ "Zwei", "Drei" ], say: "Eins zählt." },
        { undim: [ "Zwei" ], dim: [ "Eins" ], say: "Jetzt Zwei." },
        { undim: [ "Eins", "Drei" ], say: "Alle wieder." }
    ] },

    slide("s10", "Effekt je Eintrag", "PRÜFEN: Klick 1: die drei Lastbalken wischen gleichzeitig von LINKS herein (0,5 s), "
        + "der Kasten \"Last\" blendet normal (fade) ein. Klick 2: der grüne Haken zoomt auf (1 s), der mittlere Balken wischt nach "
        + "RECHTS hinaus. Endbild = statisch: alles da."),
    { op: "el.add", slide: "$s10", elements: [ box("Last", 0.5, 2, "Last"), bar("L1", 3, 2.1, 3, 0.25, "C0504D"),
        bar("L2", 3, 2.6, 1.2, 0.25, "9BBB59"), bar("L3", 3, 3.1, 2.6, 0.25, "C0504D"),
        { type: "shape", shape: "ellipse", name: "Haken", frame: { x: 6.5, y: 2.5, w: 0.45, h: 0.45 }, fill: "accent3", text: "✓",
            fontColor: "FFFFFF", fontSize: 14 } ] },
    { op: "anim.explain", slide: "$s10", mode: "replace", steps: [
        { show: [ "Last", { el: "L1", effect: "wipe", dir: "left" }, { el: "L2", effect: "wipe", dir: "left" },
            { el: "L3", effect: "wipe", dir: "left" } ] },
        { show: [ { el: "Haken", effect: "zoom", duration: 1 } ], hide: [ { el: "L2", effect: "wipe", dir: "right" } ] }
    ] },

    slide("s11", "weich und linear, gebogen", "PRÜFEN: Klick 1: zwei Punkte gleiten gleichzeitig 6\" nach rechts (2 s) -- der obere "
        + "WEICH (fährt langsam an und bremst), der untere LINEAR (gleichmäßig); beide kommen zugleich an. Klick 2: der dritte Punkt "
        + "springt auf den Anfang des Bogens (Unterkante Eins) -- sein Platz im Normalbild ist schon dort -- und folgt dem Bogen "
        + "genau bis an die linke Kante von Zwei. Klick 3: er folgt dem Bogen zurück."),
    { op: "el.add", slide: "$s11", elements: [ token("Weich", 0.5, 2), token("Linear", 0.5, 2.6),
        box("Eins", 0.5, 3.4, "Eins"), box("Zwei", 6, 5, "Zwei"), arrow("Bogen", { el: "Eins", side: "bottom" }, { el: "Zwei", side: "left" }, "curved"),
        token("Punkt", 8.5, 2) ] },
    { op: "anim.explain", slide: "$s11", mode: "replace", defaults: { move: { duration: 2 } }, steps: [
        { move: [ { el: "Weich", to: { dx: 6 } }, { el: "Linear", to: { dx: 6 }, ease: "linear" } ] },
        { move: { el: "Punkt", along: "Bogen" } },
        { move: { el: "Punkt", along: "Bogen", reverse: true } }
    ] }
])

/*  2. the acceptance example, built as the skill instructs and in its
    DESIGN style: the storyboard (confirmed with the user in a real run)
    --
    1. the browser sends GET /produkt/42 over the Internet to the load
       balancer (the first bar of the timeline wipes in);
    2. the load balancer looks at the load of the three app servers
       (their load bars wipe in);
    3. it picks the free one (checked; the busy ones dimmed) and passes
       the request on;
    4. the app server asks the database (SELECT ... id = 42), row 42
       lights up as the query arrives;
    5. one row travels back, the app server pulses: it builds the page;
    6. 200 OK travels back to the load balancer and over the Internet to
       the browser, by itself, the servers undimmed;
    7. the page builds up in the browser.
    End picture: the browser with its URL and page, the load balancer,
    three servers with their load bars and the check, the database with
    its rows, every hop with its packet as a label, the timeline.
    The slide's whole width (0.5" margins on both sides of the 13.33"
    slide; the template has no guides, and the content area tpl describe
    derives from its placeholders is narrower than the slide -- a
    diagram takes the full width), y 1.75-6.7, fonts 11 pt and up; glued
    connectors, the packets placed as labels beside their hops; then ONE
    anim.explain  */
const servers = [ [ "App1", "App-Server 1", 1.7, "C0504D", "85 %" ], [ "App2", "App-Server 2", 0.6, "9BBB59", "30 %" ],
    [ "App3", "App-Server 3", 1.6, "C0504D", "80 %" ] ]
const rows = [ [ "Z41", "41 · Tasse" ], [ "Z42", "42 · Lampe" ], [ "Z43", "43 · Stuhl" ] ]
const times = [ [ "T1", "Internet 40 ms", 3.6, "4F81BD" ], [ "T2", "LB 2 ms", 1.2, "7F7F7F" ], [ "T3", "App 30 ms", 2.9, "4F81BD" ],
    [ "T4", "DB 8 ms", 1.4, "7F7F7F" ], [ "T5", "Antwort 45 ms", 3.23, "4F81BD" ] ]
const wipe = (el, dir = "left") => ({ el, effect: "wipe", dir })
const station = (name, x, y, text, w, h, size = 14) =>
    ({ type: "shape", shape: "roundRect", name, frame: { x, y, w, h }, text, fill: "accent1", fontSize: size, fontColor: "FFFFFF" })
build("explainer-demo.pptx", [
    { op: "slide.add", layout: "Title Only", ref: "d", placeholders: { title: { text: "Der Weg einer Web-Anfrage" } },
        notes: "PRÜFEN (Normalansicht = statisches Bild, über die ganze Folienbreite): links das Browserfenster mit Adresse "
            + "shop.de/produkt/42 und fertiger Seite (Kopfzeile, Bild, Preis), daneben oben der Load Balancer, in der Mitte drei "
            + "App-Server mit Lastbalken (85 % und 80 % rot lang, 30 % grün kurz) und grünem Haken an App-Server 2, rechts die "
            + "Datenbank mit drei Zeilen; an jedem Pfeil seine Pille (GET /produkt/42 links über dem Internet-Bogen und über dem Weg zu "
            + "App-Server 2, SELECT … id = 42 über der Datenbank, 1 Zeile und zweimal 200 OK darunter), unten der Zeitstrahl über die "
            + "volle Breite. Im Film zu Beginn: keine Pillen, keine Lastbalken, kein Haken, keine Seite (nur die Adresse), kein "
            + "Zeitstrahl. Klick 1: GET /produkt/42 läuft den Bogen vom Browser zum Load Balancer (weich), Ring am Load Balancer, "
            + "Balken \"Internet\" wischt herein. Klick 2: die drei Lastbalken wischen herein. Klick 3: App-Server 1 und 3 (mit "
            + "Balken) werden blass, der Haken zoomt an App-Server 2, GET /produkt/42 läuft zu App-Server 2, Ring dort; Balken \"LB\". "
            + "Klick 4: SELECT … läuft zur Datenbank, Ring an der Datenbank, Zeile 42 wird bei Ankunft rot; Balken \"App\". Klick 5: "
            + "\"1 Zeile\" läuft zurück, App-Server 2 pulsiert, Zeile 42 wieder grau; Balken \"DB\". Klick 6: \"200 OK\" läuft zum "
            + "Load Balancer (Ring), App-Server 1 und 3 wieder kräftig; ohne Klick weiter: \"200 OK\" den Bogen zurück zum Browser "
            + "(Ring am Browser), Balken \"Antwort\"; ohne Klick baut sich die Seite auf (Kopfzeile, Bild, Preis)." },
    { op: "el.add", slide: "$d", elements: [
        /*  the browser window: its frame, its URL, the page (hidden
            until the answer is there)  */
        { type: "shape", shape: "rect", name: "Browser", frame: { x: 0.5, y: 3.0, w: 3.0, h: 2.4 }, fill: "F2F2F2", border: "A6A6A6" },
        { type: "shape", shape: "rect", name: "Adresse", frame: { x: 0.6, y: 3.1, w: 2.8, h: 0.4 }, text: "shop.de/produkt/42",
            fill: "FFFFFF", border: "BFBFBF", fontSize: 12, fontColor: "404040" },
        { type: "shape", shape: "rect", name: "Kopf", frame: { x: 0.6, y: 3.6, w: 2.8, h: 0.4 }, text: "Produkt 42", fill: "4F81BD",
            fontSize: 12, fontColor: "FFFFFF" },
        { type: "shape", shape: "rect", name: "Bild", frame: { x: 0.6, y: 4.1, w: 1.2, h: 1.2 }, text: "Bild", fill: "D9D9D9",
            fontSize: 11, fontColor: "595959" },
        { type: "textbox", name: "Preis", frame: { x: 1.95, y: 4.15, w: 1.45, h: 0.5 }, text: [ { text: "19,90 €", bold: true, size: 18 } ] },
        station("LB", 4.6, 1.85, "Load Balancer", 2.0, 0.8),
        ...servers.flatMap(([ name, label, load, fill, text ], i) => [ station(name, 7.7, 1.85 + i * 1.2, label, 2.0, 0.7),
            bar(`Last${i + 1}`, 7.7, 2.61 + i * 1.2, load, 0.3, fill, text) ]),
        { type: "shape", shape: "ellipse", name: "Haken", frame: { x: 9.5, y: 2.85, w: 0.42, h: 0.42 }, fill: "9BBB59", text: "✓",
            fontSize: 14, fontColor: "FFFFFF", margin: 0 },
        station("DB", 10.73, 2.6, "Datenbank", 2.1, 0.55),
        ...rows.map(([ name, text ], i) => ({ type: "shape", shape: "rect", name, frame: { x: 10.73, y: 3.25 + i * 0.42, w: 2.1, h: 0.36 },
            text, fill: "F2F2F2", fontSize: 12, fontColor: "404040" })),
        /*  the hops: the Internet curved, the load balancer's three
            elbows, the database's elbow  */
        arrow("Internet", { el: "Browser", side: "top" }, { el: "LB", side: "left" }, "curved"),
        ...[ 1, 2, 3 ].map((n) => arrow(`Zu${n}`, { el: "LB", side: "right" }, { el: `App${n}`, side: "left" }, "elbow")),
        arrow("Abfrage", { el: "App2", side: "right" }, { el: "DB", side: "left" }, "elbow"),
        /*  one packet per hop, a label beside it: the request above,
            the answer below  */
        pill("Anfrage", 0.5, 1.85, "GET /produkt/42", 2.0, true),
        pill("Weiter", 5.0, 2.95, "GET /produkt/42", 2.0, true),
        pill("SQL", 10.43, 2.1, "SELECT … id = 42", 2.4, true),
        pill("Zeile", 9.76, 3.55, "1 Zeile", 0.9),
        pill("OK1", 5.8, 3.45, "200 OK", 1.2, true),
        pill("OK2", 3.1, 2.6, "200 OK", 1.2),
        /*  the timeline across the whole width: where the time goes  */
        { type: "textbox", name: "Zeit", frame: { x: 0.5, y: 5.5, w: 6, h: 0.4 }, text: [ { text: "Antwortzeit 125 ms", bold: true,
            size: 14 } ] },
        ...times.map(([ name, text, w, fill ], i) => bar(name, Number((0.5 + times.slice(0, i).reduce((sum, t) => sum + t[2], 0)).toFixed(2)),
            5.9, w, 0.45, fill, text)),
        { type: "textbox", name: "Legende", frame: { x: 0.5, y: 6.4, w: 12.33, h: 0.3 },
            text: [ { text: "Pillen: was über die Leitung geht · Balken: wo die Zeit bleibt", size: 11, color: "595959" } ] }
    ] },
    { op: "anim.explain", slide: "$d", mode: "replace", steps: [
        { send: { el: "Anfrage", along: "Internet" }, show: [ wipe("T1") ],
            say: "Der Browser schickt GET /produkt/42 übers Internet -- er kennt nur die Adresse des Load Balancers." },
        { show: [ wipe("Last1"), wipe("Last2"), wipe("Last3") ], say: "Der Load Balancer schaut, wie ausgelastet die drei App-Server sind." },
        { dim: [ "App1", "Last1", "App3", "Last3" ], show: [ { el: "Haken", effect: "zoom" }, wipe("T2") ],
            send: { el: "Weiter", along: "Zu2" }, say: "App-Server 2 ist frei: er bekommt die Anfrage, die anderen beiden bleiben außen vor." },
        { send: { el: "SQL", along: "Abfrage" }, highlight: { el: "Z42" }, show: [ wipe("T3") ],
            say: "Der App-Server fragt die Datenbank: SELECT … WHERE id = 42 -- die Datenbank findet Zeile 42." },
        { send: { el: "Zeile", along: "Abfrage", reverse: true, arrive: "pulse" }, show: [ wipe("T4") ],
            say: "Eine Zeile kommt zurück; der App-Server baut daraus die Seite." },
        { send: { el: "OK1", along: "Zu2", reverse: true }, undim: [ "App1", "Last1", "App3", "Last3" ],
            say: "200 OK: die Antwort läuft zurück zum Load Balancer ..." },
        { send: { el: "OK2", along: "Internet", reverse: true }, show: [ wipe("T5") ], wait: 0, say: "... und übers Internet zum Browser ..." },
        { show: [ wipe("Kopf", "top") ], wait: 0, say: "... der die Seite aufbaut: 125 ms nach dem Klick." },
        { show: [ "Bild" ], wait: 0 },
        { show: [ wipe("Preis") ], wait: 0 }
    ] }
])
