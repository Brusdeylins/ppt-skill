Design Craft
============

How the free elements of a slide -- boxes, tiles, bars, lines, diagrams,
overlays -- get a professional look with pptc's design fields and styles,
and the rules of colour and layout behind it. Template-neutral: this file
names NO colour. Every colour is a theme slot of the current template
(`accent1`-`accent6`, `tx1`, `tx2`, `bg1`, `bg2`, `dk1`, `lt1`, `dk2`,
`lt2`); pptc writes it as a theme reference, so the deck follows the
template. Never put a hex code into an element (hex codes belong into
image prompts only, see `color-roles.md`).

The tools
---------

| Field | On | What it gives |
|---|---|---|
| `style: "card"` | textbox, shape | gradient `accent1` → `accent2` (45°), soft shadow, 0.08" radius on a rounded shape, text by contrast |
| `style: "pill"` | `roundRect` (family) | fully rounded bar, gradient left to right -- Gantt bars, tags, status chips |
| `style: "glass"` | textbox, shape | `tx1` nearly transparent, fading; a 0.75 pt hairline -- panels on dark or photo slides, quiet containers on light ones |
| `style: "heading-rule"` | `line`, connector | 2 pt gradient line -- under a section heading, as a separator |
| `fill` / `border` `{gradient}` | textbox, shape (connector `color`) | own gradients, per-stop `transparency` |
| `shadow` | textbox, shape, image | `"soft"` or `{blurPt, distPt, angle, color, transparency}` |
| `glow` | textbox, shape, image | `{color, sizePt, transparency}` -- one highlighted element |
| `radius` | rounded shapes | fixed corner radius in inches, or `"full"` |
| run `gradient` | any text | gradient text -- a title, a key figure |
| `pptcDesignStyle` | deck (`meta.props`) | every new shape takes this style |

The fields given beside a `style` win (`style: "card", fill: "accent3"` is a
card in `accent3`). `el.set` restyles existing elements the same way (the
text keeps its colour there: give `fontColor`, `lt1` on dark fills).

Choosing the deck style
-----------------------

Recommend one at deck setup, the first matching line wins:

1.  The template has dark slides or the deck is photo-led → `glass`.
2.  The user wants a restrained, document-like look (board paper,
    regulatory, print) → `plain` (then use `heading-rule` and hairlines
    only).
3.  Everything else → `card`.

Mixed decks keep the deck style and set `style` per element where a slide
needs another (a `glass` panel on a photo slide of a `card` deck).

Colour
------

-   **Template first.** The template's palette is the brand. Use its
    slots, never invent or tint colours yourself. Text `tx1`/`tx2`,
    surfaces `bg1`/`bg2`, absolute `dk1`/`lt1` only against images.
-   **60-30-10.** About 60 % of a slide is neutral surface (`bg1`), 30 %
    structure and text (`tx1`, `bg2`, hairlines), at most 10 % accent. An
    accent everywhere is no accent.
-   **Few colours.** At most three colours on a slide besides the
    neutrals: the primary accent (`accent1`), one secondary, one signal.
    More categories than that: shades of one accent, or labels instead of
    colours.
-   **Fixed meaning.** A colour means the same thing on every slide (the
    same product, phase, status). Red/green-style signals only where the
    template provides them and always with a second cue -- a label, an
    icon, a position: about one in twelve men cannot tell red from green.
-   **Contrast.** Body text needs 4.5:1 against its background, large text
    and graphic elements 3:1. pptc gives text on an `el.add` fill `dk1` or
    `lt1` by contrast; check text you colour yourself and text on photos.
-   **Gradients.** Between neighbouring accents (`accent1` → `accent2`) or
    one colour fading in transparency -- never across the colour wheel.
    One direction per deck (the styles: 45° for cards, left to right for
    bars and lines). A gradient carries emphasis; a slide full of them has
    none.
-   **Charts.** Series in the template's accent order; highlight the one
    series that carries the message and keep the rest quiet (`tx2`/`bg2`
    slots). No 3D, no gradient bars in charts.

Shape and depth
---------------

-   **One corner radius** per deck (the card radius, or `full` for pills)
    -- mixed radii look accidental.
-   **Shadow only on raised elements** (cards, a callout on a photo) --
    never on text, lines, connectors or flat panels; one shadow strength
    per deck (`"soft"`).
-   **Hairlines over frames.** Containers and grids get 0.75 pt lines in
    `tx1` at high transparency (or `bg2`), dashed (`sysDot`, `dash`) for
    secondary dividers -- not 1 pt black frames.
-   **Glass** only where something shows through it (dark or photo
    backgrounds) -- on a plain light slide use `card` or a hairline
    container. `glass` is built from `tx1`, which is light on a dark
    template; a slide with its own dark background in a LIGHT template
    keeps a dark `tx1` -- give the glass `lt1` there: `"style": "glass",
    "fill": {"gradient": {"stops": [{"color": "lt1", "transparency": 80},
    {"color": "lt1", "transparency": 95}], "angle": 90}}, "border":
    {"gradient": {"stops": [{"color": "lt1", "transparency": 40},
    {"color": "lt1", "transparency": 85}], "angle": 90}}`, text `lt1`.
-   **Glow** marks the one element in focus (a highlighted step, the
    chosen option) -- at most one per slide.

Typography
----------

-   The template's fonts only (`+mj-lt` headings, `+mn-lt` body); contrast
    by size and weight (bold vs. regular), not by more typefaces.
-   At most three levels on a slide: title, subhead, body. Size steps
    clearly apart (e.g. 28 / 18 / 14 pt); nothing below the readability
    floor (the lint `minFontPt`).
-   Left-aligned text in boxes; centred only for short labels in tiles,
    pills and circles. Labels in tiles bold, one or two short lines.
-   Gradient text at most once per deck -- the title slide or the key
    message.

Layout
------

-   **Grid.** Place on the template's guides and content area
    (`W_OFF_GUIDE` tells where an edge misses one); equal gutters between
    tiles; elements of one kind the same size.
-   **Alignment and proximity.** Align edges; group what belongs together
    (close, inside one container) and separate what does not (white
    space, a `heading-rule`).
-   **White space.** Leave roughly a third of the content area empty; a
    full slide is two slides.
-   **One focal point.** Every slide has one element the eye goes to
    first -- the accent, the glow, the largest figure; everything else is
    quieter.
-   **Repetition.** The same element for the same role on every slide
    (all phase bars are pills, all modules are cards).

Imagery
-------

-   One image style per deck (`pptcImageStyle`, `style-catalog.md`): the
    same light, colour mood and level of realism; never mix photos and
    illustrations in one deck without a reason.
-   Text on a photo only over a dark gradient overlay: a `shape` `rect` in
    front of the picture, `fill` `{gradient: {stops: [{color: "dk1",
    transparency: 100}, {color: "dk1", transparency: 25}], angle: 90}}`,
    text `lt1` -- or calm image space (`focus`) where the text sits.
-   Icons in one line style and one colour (`tx1` or the accent), the same
    size in every row.
-   Pictures may take `shadow: "soft"` when they float on a surface --
    never full-bleed pictures.

Recipes
-------

All in theme slots; frames are examples -- place them on the template's
grid.

**Section heading with a rule** -- the heading as a textbox (or the title
placeholder), a gradient line under it across the content width:

```json
{ "type": "shape", "shape": "line", "name": "Rule", "frame": { "x": 0.5, "y": 1.55, "w": 9 }, "style": "heading-rule" }
```

**Tile grid (modules, offerings)** -- equal `roundRect` cards on the grid,
bold two-line labels:

```json
{ "type": "shape", "shape": "roundRect", "name": "Tile 1", "frame": { "x": 0.5, "y": 2, "w": 2.1, "h": 1.4 },
  "style": "card", "text": [ { "text": "Module A", "bold": true } ] }
```

**Roadmap / Gantt** -- a quiet table for the grid (`"style": "Light Style 1 -
Accent 1"`, no fills), pills for the phases in front of it, the later phases
in `accent2`-led gradients only if the meaning differs:

```json
{ "type": "shape", "shape": "roundRect", "name": "Phase A", "frame": { "x": 3, "y": 2.6, "w": 2.4, "h": 0.25 }, "style": "pill" }
```

**Positioning matrix** -- a hairline container with a dashed divider,
cards inside:

```json
{ "type": "shape", "shape": "roundRect", "name": "Frame", "frame": { "x": 1, "y": 2, "w": 8, "h": 3 }, "radius": 0.08,
  "border": { "gradient": { "stops": [ { "color": "tx1", "transparency": 70 }, { "color": "tx1", "transparency": 70 } ] } },
  "borderPt": 0.75, "zOrder": "back" },
{ "type": "connector", "name": "Divider", "from": [ 5, 2 ], "to": [ 5, 5 ], "color": "tx1", "widthPt": 0.75, "dash": "sysDot" }
```

**Photo with a message** -- picture full-bleed, the overlay in front, the
text in `lt1` on the dark side of the overlay (see Imagery).

**Focus on one of several** -- the others dimmed, the one in focus with a
glow: `anim.explain` steps with `dim` and `highlight`, or a `slide.morph`
state where the others take `fill` with a high `transparency` and the
focus `glow` (see `explainer-animations.md`, `transitions.md`).

**Key figure** -- one large number as a textbox, `gradient` on its run,
a short label under it in `tx2`.

Check before delivering
-----------------------

-   Every free element has a style (its own or the deck's) or a reason to
    be plain; no hex colour anywhere in the ops.
-   At most three colours plus neutrals per slide; one accent focal point.
-   One radius, one shadow strength, one gradient direction in the deck.
-   Text contrast holds (also on photos and gradients).
-   Edges on the grid (`--dry-run --strict`: no `W_OFF_GUIDE`, no
    `W_ELEMENT_OVERLAP` you did not intend).
-   Look at the result: render it (PowerPoint, or the user's viewer) and
    check the slides as a viewer would -- design is judged by eye.
