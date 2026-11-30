Content Rules
=============

Guardrails for clean slides. These are prompt rules enforced while
writing slide content, plus the validation that backs them up.

Titles
------

-   **Action titles**: every slide title states the takeaway, not the
    topic -- `"Revenue beats forecast by 12%"`, not
    `"Q3 results"`. Reading ONLY the titles, in order, must tell
    the deck's complete story.
-   **Unique titles**: no two slides share a title (titles are also
    the stable `title:` address for later edits).
-   **Title capacity**: the title placeholder has a budget too --
    `tpl describe` reports `~N lines of ~M chars` for it (a safety buffer
    is already subtracted). Keep the action title within it; a title that
    would wrap past its box triggers `W_TEXT_OVERFLOW`, so shorten it (or,
    if the message truly needs the length, pick a layout with a roomier
    title). Title layouts are often single-line -- watch the char budget.

Body
----

-   **One message per slide**: the slide's message is fixed as ONE
    sentence in the outline before any content is written. If it does
    not fit one sentence, split the slide.
-   **6x6 guideline**: at most ~6 bullets per slide, ~6-8 words per
    bullet, indent `level` at most 2. No prose paragraphs on slides --
    details go into the speaker notes.
-   **Capacity over instinct**: `pptc tpl describe` states per
    placeholder `~N lines of ~M chars`. Write text AGAINST that
    budget. Validation: `pptc apply ... --dry-run --strict` fails with
    `W_TEXT_OVERFLOW` (exit 7) on overflow -- then SHORTEN or SPLIT,
    never rely on PowerPoint auto-shrink. That applies to SELF-AUTHORED
    text only: approved plan/user wording is never shortened without
    explicit confirmation (SKILL.md STEP 6).
-   **Consistent font sizes -- take them from the template, never invent.**
    `tpl inspect` reports each placeholder's `fontSizePt`. Use the BODY
    size for body/explanatory text and the FOOTER size (the small one) for
    source/link footnotes. Code keeps its one sidecar size; all tables
    share ONE size deckwide. Scattered ad-hoc sizes are visual noise --
    avoid size variation that has no reason.

Language and footer
-----------------

-   **Deck language**: fixed once in deck setup (asked at the STEP 3 gate
    via the Asking the User procedure when not explicitly stated),
    independent of the conversation language. ALL
    deck-facing text -- titles, bullets, notes, footer, AI note -- is
    written/translated into the deck language. Image prompts stay
    English. pptc marks every run it writes with the deck language
    (`pptcDeckLang`, a tag like `de-DE`) for spell-checking; set `lang`
    only on text in another language (a quote, a product name).
-   **Footer on every slide**: the template's footer pattern (see
    template sidecar) with the actual deck title and the CURRENT year;
    slide number and date (`slideNumber`/`date`, `pptc footer --number
    --date`) only where the pattern shows them.
    Never ship the template's placeholder title (e.g. "Insert title") or
    a stale year; when the title cannot be derived it is asked at the
    STEP 3 gate (Asking the User procedure).
-   **AI-image note**: every slide whose layout has picture
    placeholders carries a note that the images are AI-generated, in
    the deck language (de: "Bilder mit KI generiert", en: "Images
    AI-generated"), appended to the footer. Layouts without a footer
    placeholder (typically title/closing) get the note as a small
    discreet textbox near the bottom edge instead (`el.add`) -- on a
    template with guides inside the band between two horizontal guides
    below the content area, its left edge on the `contentArea`'s.

Elements (tables, charts, free shapes)
--------------------------------------

-   **Placeholders first.** Anything that is TEXT goes into a layout
    placeholder via `slide.fill` -- rich text covers fonts, sizes,
    colors, bullets and hyperlinks. Pick the layout whose placeholder
    fits the content (`tpl describe` capacities) instead of placing a
    textbox on a blank layout. `el.add` is ONLY for what placeholders
    cannot hold: tables, charts, shapes, images, connectors -- and the
    sanctioned overlays (prompt boxes, AI note where no footer
    placeholder exists). A code block is TEXT, NOT an exhibit.
-   **Code blocks / file trees are placeholder text, not `el.add`
    textboxes.** Put them in a content body placeholder (a
    title-plus-content layout) via `slide.fill`, with every run in the
    template's **code font** (from the template sidecar, e.g. a
    monospace family member) and **bullets turned off** (`bullet: false`),
    preserving leading spaces for indentation. Do NOT build a free
    textbox "code card" -- that bypasses the template. (A `ppt-prepare`
    plan may label such a slide layout type "code block"; that maps to a
    BODY PLACEHOLDER filled with the code font, not to `el.add`.)
-   Slides that receive free elements via `el.add` ALWAYS use a layout
    WITHOUT text placeholders in the content area (role "blank" --
    title plus empty surface). Elements must never sit on top of body
    placeholders; that layout role comes from the template sidecar or,
    failing that, the layout whose only placeholder is the title.
-   **Chart numbers come from the user.** A chart shows the user's
    data, never placeholder or estimated figures: missing values,
    units or periods are asked for, not made up. A chart that is
    already in the deck keeps its formatting -- new numbers go into it
    in place (`el.set` `data` after reading its current `chart` data
    with `state --level full`), it is not rebuilt.
-   Position elements on the template's own grid: `tpl inspect`/`describe`
    report a **`contentArea`** (the body region snapped to the master's
    guides) and the raw `guides`. Place a full-width table at the
    `contentArea` frame; centre a narrower textbox/diagram within it. This
    aligns every element to the template instead of guessing coordinates.
-   **Stay inside the contentArea -- never cross the guides.** EVERY
    `el.add` element (table, SVG/native diagram, textbox) must lie FULLY
    within the `contentArea`: its top at or below `contentArea.y` (do NOT
    start in the title band above it), its bottom at or above
    `contentArea.y + h`, and its left/right within the side guides. When a
    slide stacks a table or diagram AND an explanation textbox, the two
    TOGETHER must fit inside the contentArea height -- shrink rows or text,
    or step font sizes down within the template's scale (never below the
    lint floor), to fit; never let an element overflow the guides or the
    slide.
-   **Edges ON the guides.** Set element edges exactly on the guides /
    `contentArea` edges `tpl inspect` reports (e.g. `x` = the left guide,
    `x + w` = the right guide) -- inside the content area is not enough:
    an edge a little off a guide (0.9" instead of 0.68") shows as a
    misalignment against the template's own placeholders. Columns of
    cards share guide-aligned outer edges: the first card starts on the
    left guide, the last one ends on the right guide, equal gaps between.
    A guide inside the content area (e.g. the centre guide) is a gutter
    axis, not an edge: place the columns symmetric around it with equal
    gaps (two columns: each ends/starts half a gap from it). Source
    lines, notes and kickers may sit in a band between two adjacent
    horizontal guides above or below the content area.
    A textbox's text starts 0.1" inside its box (the default inner
    margin): when the TEXT must align with the guide, give the textbox
    `margin: [0, t, 0, b]` (or `margin: 0`) with its box edge on the
    guide. pptc checks this on templates with guides: `W_OFF_GUIDE` names
    the element, the edge and the position to snap it to (exempt:
    background panels and images at the back, lines, connectors,
    full-bleed elements at a slide edge).
-   **Native diagrams: glue the arrows.** A flow, process or structure
    diagram built from shapes joins them with connectors GLUED to the
    shapes (`from`/`to` `{el, side}`), never with free lines or arrow
    shapes laid between them: glued connectors sit exactly on the
    shapes' edges and follow them when a shape moves (`el.set` frame --
    pptc routes them anew), so the diagram stays editable in PowerPoint.
    One routing style per diagram (`elbow` for flowcharts and hierarchies,
    `straight` for chains), one connector colour and width (a theme slot,
    e.g. `tx1` or `accent1`), arrowheads only where the direction means
    something; `dash` only for a second kind of relation (optional,
    feedback), the same dash for it everywhere. Name every shape the
    connectors glue to (`name`), so later edits address it.
-   **Uniform tables.** Across the deck all tables share ONE look, and
    that look is the template's TABLE STYLE, not hand-colouring: give
    every table the same `style` -- the deck's default table style
    (`state --level full` -> `tableStyles.default`), else a style the
    template defines (`tableStyles.defined`), else the built-in accent
    style of the primary slot (`"Medium Style 2 - Accent 1"`; honor a
    sidecar primary-slot override, see `color-roles.md`: Accent N) -- and
    leave `headerBg`/`headerFg`/`altRowBg`/`border` and cell fills out,
    as every given colour overrides the style. Banding: header row with
    `headers` (automatic), banded rows from four body rows on (automatic
    with a style; `bandRow: false` for short tables), `firstCol` when the
    first column names the rows, `lastRow` for a total row. Only when no
    template style fits, hand-colour ONE look for all tables: header fill
    = the primary accent with white text (`"headerBg": "accent1"`,
    `"headerFg": "bg1"` -- slot names follow the template), a light
    `altRowBg`, a subtle `border`. Either way: single-line headers and a
    FIXED `headerHeight`/`rowHeight` (data `style`) so header bands and
    row heights match on every slide. Set `colWidths` when columns differ
    in content (a narrow number column, a wide text column) and
    `colAlign` to right-align number columns; merge cells
    (`colspan`/`rowspan`) only for real group headers. A cell `fill`
    signals something (the key figure, a status) -- one or two per table,
    never decoration; its text contrasts automatically. An existing table
    keeps its look: edit cells, rows and columns in place (`el.set`), and
    restyle it (`el.set` `style`) only on the user's request or to bring
    a hand-coloured pptc table onto the template's style.
-   **Alt text.** Every image and chart carries an `altText` in the deck
    language that says what it shows (screen readers, accessibility
    checks); decorative shapes need none. Missing alt text on an existing
    element is set with `el.set` `altText`, never by re-adding it.
-   **Images are replaced only on request.** `el.set` `image` swaps the
    picture in place (frame and animations stay, the image is cropped to
    fit the frame; a contain-fitted picture gets the new image contained)
    and the old image
    is gone from the deck -- do it only when the user explicitly asks for
    that image to change, never as a side effect of another edit. The
    old alt text stays with the picture: set `altText` for the new image
    in the same `el.set`.
-   **Never cover existing text fields** (placeholders incl. the
    footer/slide-number area, textboxes, tables, charts) with a new
    element -- prompt boxes and the AI-note textbox (where no footer
    placeholder exists) are the only sanctioned overlays, and even the
    AI note must not sit on text. pptc enforces this: `W_ELEMENT_OVERLAP`
    names the covered shape (also for an element `el.set` moves); under
    `--strict` the apply fails (exit 7). On a finding, REPOSITION the
    element, never ignore it. A background panel behind text is no
    overlay: give it `zOrder: "back"` -- it lies behind every shape and
    raises no finding itself. The lint counts text placeholders, the
    footer band, textboxes and shapes with text, tables, charts and
    groups; a panel WITHOUT text, pictures and lines never count (text
    placed on a text-less panel, now or in a later apply, raises nothing),
    a panel with text counts unless it was sent to the back in the same
    ops document, and a panel `el.set` gives text (not at the back) is a
    finding for every element lying over it.
-   **Element font sizes -- from the template, readable, few.** Free
    `el.add` elements (chips, cards, captions, diagram labels,
    annotations) carry no template size of their own -- NEVER invent one.
    Derive every element size from the template's own scale: `tpl
    inspect` reports each placeholder's `fontSizePt`. Use the BODY size
    for primary element text (card titles, central diagram labels), one
    step below it for secondary text (chips, card subtexts, annotations),
    and the template's SMALLEST placeholder size for captions, helper
    labels and hints; sizes the sidecar fixes itself (e.g. the code font)
    always win. Keep to **3-4 sizes per slide**; scattered ad-hoc sizes
    are visual noise. As a pure legibility backstop pptc enforces a
    floor: `W_FONT_TOO_SMALL` names any run/element below the minimum
    (default 8pt, tune with `--min-font-pt`, `0` disables); under
    `--strict` the apply fails (exit 7). Footer/slide-number/date
    placeholders and prompt boxes are exempt -- footnote-scale text
    belongs in the footer placeholder, not a tiny free textbox.

Self-explanatory slides (decks READ without a presenter)
--------------------------------------------------------

When the deck is self-study material -- read with no speaker to fill the
gaps (the briefing says so) -- every slide must stand on its own. A bare
exhibit (code, table, diagram, image) under a title is NOT enough.
(Assertion-Evidence, Alley; "slidedoc", Duarte; multimedia principles,
Mayer.)

-   **Assertion title + takeaway -- land a point.** The title is a
    full-sentence claim; the slide also carries a one-line plain-language
    **takeaway** -- the "so what / what this means for you" -- besides the
    exhibit. Every slide closes on a POINT: a conclusion (the
    implication) or a pointed question ("wouldn't it be better if ...?").
    Showing the status quo alone is not a finished slide.
-   **Explain every exhibit, for a beginner:**
    -   *Code:* a lead-in sentence (what it shows) + highlight the key
        line + a one-line plain-language takeaway; keep <= ~15 lines.
    -   *Table:* a lead-in/takeaway sentence; gloss what the columns and
        entries MEAN for a beginner (units, plain words); highlight the
        key row/cell. Explanatory prose that does not fit a placeholder
        goes in a **textbox beside the table, in the template's body font
        and size** (sidecar) -- a sanctioned exception to "placeholders
        first" for explaining an `el.add` exhibit.
    -   *Diagram:* label parts NEXT TO them (spatial contiguity), never in
        a separate legend.
-   **Signal the point.** Bold/colour/highlight the ONE element that
    carries the message (key code line, key cell). One key point per slide.
-   **Sparse slide -> side-image layout.** If a slide carries little text
    (a few short bullets or one short statement), do NOT ship a near-empty
    full-width text slide: choose a TEMPLATE LAYOUT WITH A SIDE PICTURE
    placeholder (bullets + image) and a MEANINGFUL image -- or an
    infographic that proves the message -- never decoration. Accept a
    SHORTER assertion title when the side-image layout's title area is
    narrow; the image earning its half of the slide beats empty space.
    Reserve full-width text layouts for genuinely text-dense slides.
-   **Cite on the slide.** Put the source (a short `Source: <url>`) on the
    slide where the claim/data/quote appears; a references-only-at-the-end
    slide is not enough for a read-alone deck. One representative source
    per slide; the full list still closes the deck.
-   **Word budget.** Read-alone slides may carry more text than a live
    slide (~100-250 words, the slidedoc range) -- enough to be
    self-explanatory, but skimmable: visual hierarchy, bold keywords, one
    idea per slide.

Speaker notes
-------------

-   **Presented decks:** every content slide gets notes via the `notes`
    field: 40-70 words covering the core message, key numbers, and the
    transition to the next slide.
-   **Self-study / teaching decks SKIP notes** -- the slide is read without
    a presenter, so it must be self-contained; the explaining text belongs
    ON the slide, not in a notes pane no one opens.
-   Slides with charts/images additionally get 1-2 sentences
    describing the visual (doubles as accessibility text) -- on a self-study
    deck this description is on the slide, not in notes.

Structural slides
-----------------

-   **Agenda** derives from the chapter titles, one bullet each; each
    bullet links to its chapter divider (run `hyperlink: "slide:$ref"`, or
    `slide:title:<chapter title>` on an existing deck). When chapters are
    added/renamed/removed, update the agenda slide -- entries and links --
    in the same ops document (`slide.fill` on the agenda slide).
-   **Sections follow the chapters.** Each chapter divider starts a
    PowerPoint section (`section` fill field) named after the chapter
    (short form, deck language); the title and agenda slides get a leading
    section of their own (e.g. "Intro"), started on slide 1 so no "Default
    Section" appears. Renamed or removed chapters update their section in
    the same ops document (`section.rename`, `section.rm`).
-   **Back to the agenda** (click-through decks: self-study, kiosk, long
    workshops): a small shape on chapter dividers, placed clear of text
    and footer, with `hyperlink: "slide:title:<agenda title>"` -- not on
    presented decks unless the user asks.
-   **Chapter divider** carries the chapter title AND a one-line chapter
    **conclusion** as a subtitle (an advance organizer: what the chapter
    concludes), synthesized from the chapter's slides and their takeaways.
    Its image synthesizes the WHOLE chapter (see `prompt-formula.md`), not
    just the title.
-   **Chapter summary.** Each chapter ENDS with a "Key takeaways" slide:
    2-4 short bullets distilled from the chapter's slides (close on the
    chapter conclusion). This is segmenting + retrieval for self-study decks.
-   **Closing slide** carries a call-to-action, not a summary.
-   Business decks follow SCQA where it fits: situation, complication,
    question, answer -- recommendation early, not last.

Final checklist (report unanswered items to the user)
------------------------------------------------------

- [ ] Titles alone tell a coherent story (read in order)
- [ ] Every slide has exactly one message
- [ ] No placeholder over capacity (`--dry-run --strict` passes)
- [ ] Speaker notes on every content slide (presented deck) / no notes
      (self-study deck)
- [ ] Agenda matches the actual chapters, and its entries jump to them
- [ ] One section per chapter, named like it (no stray "Default Section")
- [ ] Every image and chart carries alt text in the deck language
- [ ] Image prompts use template hex codes and the deck-wide styles
- [ ] All slide titles unique
- [ ] All deck text in the deck language (no conversation-language leaks)
- [ ] Footer carries the deck title and the current year on every slide
- [ ] AI-image note present on every slide with picture placeholders
- [ ] Self-study deck: each slide stands alone -- assertion title + a
      plain-language takeaway; no bare code/table/diagram exhibit
- [ ] Code/table/diagram explained for a beginner; key line/cell signalled
- [ ] A representative source/URL is cited on each slide that makes a
      claim or shows data (not only on the closing references slide)
- [ ] Sparse slides use a meaningful image/infographic, not empty space
