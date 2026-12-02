Explainer animations
====================

An explainer animation makes a concept understandable step by step --
a request travelling through a system, a process building up, a state
that changes. It is built from native, editable, brand-coloured
elements (shapes, connectors, a small token, a text) and ONE
`anim.explain` op that says what happens per click. pptc expands the
steps into PowerPoint's own effects (the same ones `anim.set` writes),
so the result plays and stays editable in PowerPoint's Animation Pane.

When to make one -- and when not
--------------------------------

- Only when the user asks for an animation or an explanation "step by
  step", or the approved plan names one. A static diagram is the
  default.
- Only for content that HAS a sequence: a flow (data, a request, money,
  material moving along a path), a build-up the presenter talks through
  (process steps, layers), a state change (before/after, step 1 ->
  step 2). A list of facts, a quote, a chart without a story need none.
- Restraint: one idea per click, three to seven steps per slide, the
  same treatment for the same role (a token always travels, the active
  element is always highlighted in the same colour). No decoration, no
  effect for its own sake.
- Timeline or Morph -- choose by what changes:

  | The concept | Use |
  |---|---|
  | something appears, is highlighted, travels along a path, leaves -- on ONE picture | `anim.explain` (timeline on one slide) |
  | the picture itself changes: elements re-arrange, resize, a state turns into another, a zoom into a detail | `slide.morph` (a series of slides, `references/transitions.md`) |
  | both: a flow on one picture, then the architecture changes | `anim.explain` on the first slide, `slide.morph` to the next |

The workflow
------------

1. **Storyboard first.** Write the steps in plain language, one idea per
   click, and what the end picture shows -- e.g.
   "1. the browser sends the request to the load balancer (the token
   travels, the load balancer lights up); 2. ... ; end: all four tiers,
   all arrows, all four sentences". Show it to the user and get it
   confirmed (Asking the User procedure) BEFORE building anything.
2. **Read the slide first** when it exists: `pptc state <deck> --slide
   SEL --level full` -> the elements and their names, `animations`
   (an existing timeline), `notes`. An existing timeline is someone's
   work: ask the user before replacing it (`mode: "replace"`), or keep
   it and add yours after it (`mode: "append"`).
3. **Place the elements with the layout rules** (content area and
   guides from `tpl describe`, the lints): every element a step names
   gets a NAME (`el.add` `name`). Boxes that get a colour highlight need
   a `fill`. Flows use connectors GLUED to their boxes (`from`/`to`
   `{el, side}` -- rectangles, rounded rectangles, ellipses, diamonds and
   the common flowchart shapes glue; a `can` or `cube` does not, use a
   rounded rectangle for a database). A token is a small ellipse
   (0.3 in) in a contrasting accent, added LAST (on top), placed at the
   start of the first connector it travels (pptc puts its centre exactly
   there). The explanation on the slide is ONE text with one paragraph
   per step, shown paragraph by paragraph.
4. **One `anim.explain`** with all steps. `mode: "replace"` builds the
   slide's explainer anew (a re-run replaces its own previous one);
   `"append"` adds to an existing timeline. Build the elements first and
   the explainer last -- in the same ops document is fine.
5. **Check and report.** React to the warnings (below); `state --level
   full` lists the effects as the normal flat list. Tell the user per
   click what happens ("click 1: the request travels from the browser
   to the load balancer, which lights up; ...") and that it plays in
   the slide show (not in the normal view).

Readable without animation
--------------------------

Print, PDF, a handout and a viewer without animations show the STATIC
picture: every element at its place, every paragraph, the original
colours, the token at its start. It must tell the story on its own:

- every element that matters stays on the slide -- `hide` only helper
  elements (the token, a cue, a cover over nothing);
- the explanation text holds every step's sentence;
- highlights only mark, they carry no meaning the static picture lacks;
- a token that travels shows where the flow starts.

`W_ANIM_STATIC` warns when a hidden element lies over text (the static
picture shows it, not the text) or a move ends over text and the
element stays (the slide show's end picture hides that text) -- move the
element off the text. "Over text" means over the text itself, not over
the box around it: a token ending on a box's edge beside its label (the
end of a connector glued to the box) is fine -- also when the boxes are
grouped (a group's text is its elements' texts) --, and a token a later step
hides (`hide`, its last effect an exit) is not in the end picture at
all. A move `along` a connector is checked when the apply runs (the
connector as routed), not under `--dry-run`; with `--strict` that apply
fails and writes nothing -- let the token end beside the text (a last
`to` move, a connector ending at a box's edge) or hide it in a later
step.

The op
------

```json
{ "op": "anim.explain", "slide": "title:Request flow", "mode": "replace",
  "on": "main",
  "defaults": { "show": { "effect": "fade", "duration": 0.5 } },
  "steps": [
    { "show": [ "Token", { "el": "Steps", "paragraph": 0 } ],
      "move": { "el": "Token", "along": "Arrow1" },
      "highlight": { "el": "Balancer" },
      "say": "The browser sends the request to the load balancer." },
    { "move": { "el": "Token", "along": "Arrow1", "reverse": true },
      "highlight": { "el": "Browser", "style": "pulse" }, "wait": 0.5 } ] }
```

- **A step** is one click; everything in it plays at once. `wait: s`
  plays it `s` seconds after the previous step ends, without a click
  (`wait: 0`: right after it) -- for a chain that continues by itself.
- **`show` / `hide`**: names (or a group child's path) or paragraphs
  `{el, paragraph: n | [first, last]}`; fade 0.5 s by default. An
  element (or paragraph) whose first show/hide is a `show` starts hidden;
  all others are static.
- **`highlight`**: `{el}` gives its fill a colour (default `accent2`,
  `color` for another) until the next step brings its own fill back (as
  the slide gives it: a theme colour stays the theme slot, with its
  lighter/darker variant) -- the element needs a solid `fill`; `{el, style: "pulse"}` pulses it once
  (no fill needed). One element or a list.
- **`move`**: `{el, to: {dx, dy}}` (inches) or `{el, to: {x, y}}` (its
  top-left corner) from where its earlier moves left it (appended: also
  those of the existing timeline); `{el, along: "Connector", reverse?}`
  along a straight or elbow connector, from its start (`reverse`: from
  its end). The element's first move along a connector puts its centre
  on that start (its frame changes) -- not when the timeline appended to
  already moved it; a later one first crosses to the connector's start
  (through the box between two connectors). The path follows the connector as it lies when the op
  applies: place and route first, explain last -- after moving boxes,
  run the explainer again (`mode: "replace"`). One element or a list.
- **`say`**: what the speaker says at this step -- one paragraph of the
  speaker notes, written as `[n] text` (step n). Other paragraphs of the
  notes stay: set an intro with `slide.add`/`slide.fill` `notes` BEFORE
  the `anim.explain` (a later `notes` replaces all of them). A re-run
  with `mode: "replace"` replaces exactly the `[n]` paragraphs (they go
  where the first old one stood); `"append"` numbers on. The sequence a
  click on a button starts writes `[Button n] text`. `anim.clear` and
  `anim.set` `mode: "replace"` remove effects only: the `[n]` paragraphs
  stay (a later `append` numbers on from them) -- only `anim.explain`
  `replace` and `slide.morph` manage them; when you clear an explainer
  for good, set the notes without them (`slide.fill` `notes`).
- **`mode: "append"`** continues the existing timeline: the steps start
  from what it leaves visible -- a token it hid must be shown again
  before it moves or is highlighted, a paragraph it showed is visible --
  and where it left the elements it moved: an element's first move
  starts at the end of its last motion path in that sequence (`to
  {dx, dy}` from there; `along` crosses from there to the connector's
  start, the element's frame stays where it is, so the existing paths
  still play from the right place). pptc follows motion paths made of
  lines (its own moves, `lineRight`-like paths); an element the timeline
  moved on a curve (e.g. a path drawn in PowerPoint) cannot move in an
  appended step (`E_SCHEMA`) -- explain the sequence anew with
  `mode: "replace"` (ask first), or leave that element's moves out.
- **`on: {click: "Button"}`**: the steps play when the presenter clicks
  that element (an interactive explainer) instead of on the slide's
  clicks.
- **`defaults`**: `show` / `hide` `{effect, dir, duration}` (an entrance
  / exit effect of `pptc help anim`, e.g. `wipe` `dir: "left"`),
  `highlight` `{color, duration}`, `move` `{duration}` (default 1 s).

What stays unchanged: every element (the token's frame excepted when it
first moves along a connector), the slide's other sequences, an existing
timeline with `append`, the other notes paragraphs. `el.rm` of an
element takes its effects along; `slide.copy` keeps the explainer;
`slide.morph` drops it on the copy, with its `[n]` and `[Button n]`
notes paragraphs (the copy's other notes paragraphs stay).

Errors
------

- `E_ADDR_NOTFOUND` -- a name the slide does not have (the message names
  the step, `steps[2]`, and lists the available names).
- `E_SCHEMA` -- a show of an element already visible, a hide of a hidden
  one, a highlight or move of a hidden one (show it before or in that
  step), an element shown whole AND by paragraph, a colour highlight on
  an element without a fill (give it one, or use `pulse`), `along` a
  non-connector or a curved connector, an appended move of an element
  the timeline moved on a curve, an unknown default effect (the
  valid ones are listed), a step with only `say`/`wait`, a `say` with a
  line break; `el.rm` of a connector an explainer of the same document
  moves along (remove the move first).
- `W_ANIM_STATIC` -- see above. `W_MORPH_UNMATCHED` (with `slide.morph`)
  -- an element meant to morph has no partner on the slide before: it
  fades instead; give both the same `!!name` (`el.set rename`).
  `W_MORPH_HIDDEN` -- the Morph slide is hidden (a `slide.morph` copy of
  a hidden slide stays hidden): ask the user whether to show it. Tell the
  user what the warning means for the slide show, in plain words.

Example 1 -- a request through a three-tier architecture
-------------------------------------------------------

Storyboard (confirmed with the user): 1. the browser sends the request
to the load balancer; 2. it passes it to a free app server; 3. the app
server asks the database; 4. the answer travels back to the browser,
which shows the page. End picture: four boxes, three arrows, four
sentences. Content area here x 0.5-9.5 in, y 1.75-6.7 in (take yours
from `tpl describe`).

```json
{ "ops": [
  { "op": "slide.add", "layout": "Title Only", "ref": "flow",
    "placeholders": { "title": { "text": "How a web request travels" } },
    "notes": "One request, four stops -- and the same way back." },
  { "op": "el.add", "slide": "$flow", "elements": [
    { "type": "shape", "shape": "roundRect", "name": "Browser", "frame": { "x": 0.5, "y": 2.2, "w": 1.8, "h": 1 }, "text": "Browser", "fill": "accent1" },
    { "type": "shape", "shape": "roundRect", "name": "Balancer", "frame": { "x": 2.9, "y": 2.2, "w": 1.8, "h": 1 }, "text": "Load balancer", "fill": "accent1" },
    { "type": "shape", "shape": "roundRect", "name": "App", "frame": { "x": 5.3, "y": 2.2, "w": 1.8, "h": 1 }, "text": "App server", "fill": "accent1" },
    { "type": "shape", "shape": "roundRect", "name": "DB", "frame": { "x": 7.7, "y": 2.2, "w": 1.8, "h": 1 }, "text": "Database", "fill": "accent1" },
    { "type": "connector", "name": "Hop1", "from": { "el": "Browser", "side": "right" }, "to": { "el": "Balancer", "side": "left" }, "endArrow": "triangle" },
    { "type": "connector", "name": "Hop2", "from": { "el": "Balancer", "side": "right" }, "to": { "el": "App", "side": "left" }, "endArrow": "triangle" },
    { "type": "connector", "name": "Hop3", "from": { "el": "App", "side": "right" }, "to": { "el": "DB", "side": "left" }, "endArrow": "triangle" },
    { "type": "textbox", "name": "Steps", "frame": { "x": 0.5, "y": 3.9, "w": 9, "h": 2.4 },
      "text": "1. The browser sends the request to the load balancer.\n2. The load balancer passes it to a free app server.\n3. The app server asks the database.\n4. The answer travels back; the browser shows the page." },
    { "type": "shape", "shape": "ellipse", "name": "Request", "frame": { "x": 2.15, "y": 2.55, "w": 0.3, "h": 0.3 }, "fill": "accent2" }
  ] },
  { "op": "anim.explain", "slide": "$flow", "mode": "replace", "steps": [
    { "show": [ "Request", { "el": "Steps", "paragraph": 0 } ], "move": { "el": "Request", "along": "Hop1" },
      "highlight": { "el": "Balancer" }, "say": "The browser only knows the load balancer's address." },
    { "move": { "el": "Request", "along": "Hop2" }, "highlight": { "el": "App" },
      "show": [ { "el": "Steps", "paragraph": 1 } ], "say": "The load balancer spreads the load over the app servers." },
    { "move": { "el": "Request", "along": "Hop3" }, "highlight": { "el": "DB" },
      "show": [ { "el": "Steps", "paragraph": 2 } ], "say": "The app server needs data and asks the database." },
    { "move": { "el": "Request", "along": "Hop3", "reverse": true }, "highlight": { "el": "App" },
      "show": [ { "el": "Steps", "paragraph": 3 } ], "say": "The answer travels back: first to the app server, which builds the page ..." },
    { "move": { "el": "Request", "along": "Hop2", "reverse": true }, "highlight": { "el": "Balancer" }, "wait": 0 },
    { "move": { "el": "Request", "along": "Hop1", "reverse": true }, "highlight": { "el": "Browser", "style": "pulse" }, "wait": 0 },
    { "hide": [ "Request" ], "wait": 0, "say": "... then via the load balancer to the browser, which shows it." }
  ] } ] }
```

Report: "Click 1: the request (red dot) travels from the browser to the
load balancer, which lights up; sentence 1 appears. Click 2: on to the
app server ... Click 4: the answer travels back to the app server, then
by itself to the load balancer and the browser, which pulses; the dot
fades. Without animation the slide shows all four tiers, the arrows and
all four sentences."

Example 2 -- a process that builds up, the current step highlighted
------------------------------------------------------------------

```json
{ "op": "anim.explain", "slide": "title:Our release process", "mode": "replace", "steps": [
  { "show": [ "Plan" ], "highlight": { "el": "Plan" }, "say": "Everything starts with a plan the team agrees on." },
  { "show": [ "Arrow1", "Build" ], "highlight": { "el": "Build" }, "say": "Then we build in small increments." },
  { "show": [ "Arrow2", "Test" ], "highlight": { "el": "Test" }, "say": "Every increment is tested automatically." },
  { "show": [ "Arrow3", "Ship" ], "highlight": { "el": "Ship", "color": "accent6" }, "say": "What passes, ships." },
  { "highlight": { "el": "Ship", "style": "pulse" }, "say": "And the loop starts again." } ] }
```

Four boxes `Plan`, `Build`, `Test`, `Ship` (each with a `fill`) and the
glued connectors `Arrow1`..`Arrow3` between them were placed before.
Each step shows the next box with its arrow and colours it; the box of
the previous step returns to its own fill at the same click. The static
picture shows the whole process.

Example 3 -- before and after with Morph
---------------------------------------

A state change is a Morph, not a timeline: the monolith on slide
"Today" splits into services on the next slide.

```json
{ "ops": [
  { "op": "el.set", "slide": "title:Today", "name": "Core", "rename": "!!Core" },
  { "op": "slide.morph", "from": "title:Today", "ref": "after", "changes": [
    { "op": "el.set", "name": "Title 1", "text": "Tomorrow: services" },
    { "op": "el.set", "name": "!!Core", "text": "Orders", "frame": { "x": 0.5, "y": 2.5, "w": 2.6, "h": 1.2 } },
    { "op": "el.add", "elements": [
      { "type": "shape", "shape": "roundRect", "name": "Billing", "frame": { "x": 3.7, "y": 2.5, "w": 2.6, "h": 1.2 }, "text": "Billing", "fill": "accent1" },
      { "type": "shape", "shape": "roundRect", "name": "Shipping", "frame": { "x": 6.9, "y": 2.5, "w": 2.6, "h": 1.2 }, "text": "Shipping", "fill": "accent1" } ] } ] } ] }
```

`Title 1` is the title placeholder's name as `state` lists it (a slide
pptc added names it `PptcPh-0`). The box `Core` changes its text, so it
morphs only as a `!!` pair --
rename it BEFORE `slide.morph` (the copy keeps the name). Check
`result.morph`: `!!Core` pairs (`match: "!!"`), `Billing` and
`Shipping` fade in. Each slide reads on its own. Combine with Example 1
when the new architecture gets its own request flow: an `anim.explain`
on the Morph slide after `slide.morph`.
