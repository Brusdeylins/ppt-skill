Explainer animations
====================

An explainer animation makes a concept understandable step by step --
a request travelling through a system, a process building up, a state
that changes. It is built from native, editable, brand-coloured
elements (shapes, connectors, labelled packets, a text) and ONE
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

Designing an explainer
----------------------

A dot gliding between grey boxes is correct and boring. What makes an
explainer worth watching is that it SHOWS THE SUBJECT -- the audience
recognises what they know and sees what they did not. Design the
storyboard with these, in this order:

- **The subject's own details.** Real values instead of abstract
  boxes: the URL in the browser's address bar (`shop.example/product/42`),
  the query (`SELECT ... WHERE id = 42`), the load of each server, the
  rows of the table, the price on the page. Short, concrete, readable.
- **The state at every station.** Each station shows what it knows or
  does: load bars under the servers, a check mark at the one chosen,
  the others dimmed (`dim`), the row that was found lit up
  (`highlight`), the page building up in the browser (`show` its parts).
- **Packets that carry what they transport.** One packet per hop, a
  pill (`roundRect`, about 0.4 in high, its text the content in bold
  11-12 pt with some padding: `GET /product/42`, `200 OK`, `1 row`)
  sent along its connector (`send`).
  In the static picture (print, PDF, normal view) the packet is a
  LABEL of its hop -- place it beside the connector, above its middle
  for the request, below for the answer --, so the picture reads
  without the animation. A dot and its label grouped is a packet too.
- **Arrival you can see.** Each packet ends in a ring at the element
  it reaches (`arrive: "ripple"`, the default) or the element pulses
  (`"pulse"`); a highlight in the same step lights up as the packet
  arrives.
- **Smooth motion.** Moves and sends ease in and out by default (as
  PowerPoint's own paths); keep it. A curved connector (`route:
  "curved"`) for a hop that is "far away" (the Internet) reads well.
- **A progress element.** A timeline of bars that wipe in as the story
  advances (`show` items with `"effect": "wipe", "dir": "left"`), each
  bar labelled with its stretch (`Internet 40 ms`) -- the static picture
  then shows the whole story at once.
- **Room to read.** Use the whole content area -- take it from `tpl
  describe` (and its guides) and spread the diagram over its FULL WIDTH;
  when the template has no guides and its content area comes out
  narrower than the slide (a narrow body placeholder), use the slide's
  width with the same margins. Text at least 11 pt (fine print aside),
  stations about 14 pt, load bars and timeline bars thick enough to
  carry a label (0.3-0.45 in).
- **Restraint still rules.** One idea per click, the same treatment for
  the same role, no effect for its own sake, the static picture
  complete (every packet a label, every station with its state).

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
   rounded rectangle for a database). A packet is a small pill (its
   text what it carries) per hop, placed beside its connector as a
   label, added after the connectors (on top). A token that MOVES (not
   sent) is a small ellipse (0.3 in) in a contrasting accent, placed at
   the start of the first connector it travels (pptc puts its centre
   exactly there). When the picture needs words, the explanation is ONE
   text with one paragraph per step, shown paragraph by paragraph; with
   packets, station states and a timeline the picture often speaks for
   itself (the speaker notes hold the sentences).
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
colours (nothing dimmed), the token at its start, every packet at its
label place. It must tell the story on its own:

- every element that matters stays on the slide -- `hide` only helper
  elements (the token, a cue, a cover over nothing);
- every packet stands as the label of its hop;
- the explanation text (or the timeline's labels) holds every step;
- highlights and dims only mark, they carry no meaning the static
  picture lacks;
- a token that travels shows where the flow starts.

`W_ANIM_STATIC` warns when a hidden element -- a packet too: its label
place -- lies over text (the static picture shows it, not the text) or a move ends over text and the
element stays (the slide show's end picture hides that text) -- move the
element off the text. "Over text" means over the text itself, not over
the box around it: a token ending on a box's edge beside its label (the
end of a connector glued to the box) is fine -- also when the boxes are
grouped (a group's text is its elements' texts) --, and a token a later step
hides (`hide`, its last effect an exit) is not in the end picture at
all. The end picture is that of the sequence that moves the token: a
`hide` in another sequence (a button's) does not take it out -- the
button may never be clicked. A move `along` a connector is checked when the apply runs (the
connector as routed), not under `--dry-run`; with `--strict` that apply
fails and writes nothing -- let the token end beside the text (a last
`to` move, a connector ending at a box's edge) or hide it in a later
step. The check (and every path) holds for the slide as the explainer
drew it: after moving a packet, a box or a connector of a hop in a
later apply, run the explainer again with `mode: "replace"`.

The op
------

```json
{ "op": "anim.explain", "slide": "title:Request flow", "mode": "replace",
  "on": "main",
  "defaults": { "show": { "effect": "fade", "duration": 0.5 } },
  "steps": [
    { "send": { "el": "Req", "along": "Hop1" },
      "show": [ { "el": "Bar1", "effect": "wipe", "dir": "left" } ],
      "say": "The browser sends the request to the load balancer." },
    { "send": { "el": "Fwd", "along": "Hop2" }, "dim": [ "App1", "App3" ],
      "highlight": { "el": "App2" } },
    { "send": { "el": "Ok", "along": "Hop1", "reverse": true, "arrive": "pulse" },
      "undim": [ "App1", "App3" ], "wait": 0.5 } ] }
```

- **A step** is one click; everything in it plays at once. `wait: s`
  plays it `s` seconds after the previous step ends, without a click
  (`wait: 0`: right after it) -- for a chain that continues by itself.
- **`show` / `hide`**: names (or a group child's path) or paragraphs
  `{el, paragraph: n | [first, last]}`; fade 0.5 s by default. An item
  takes an effect of its own: `{el, paragraph?, effect?, dir?,
  duration?}` -- a load bar `{ "el": "Load1", "effect": "wipe", "dir":
  "left" }`, a check mark `{ "el": "Check", "effect": "zoom" }` (entrance
  effects for `show`, exit effects for `hide`, `pptc help anim`; a `dir`
  or `duration` alone applies to the default effect). An element (or
  paragraph) whose first show/hide is a `show` starts hidden; all others
  are static.
- **`highlight`**: `{el}` gives its fill a colour (default `accent2`,
  `color` for another) until the next step brings its own fill back (as
  the slide gives it: a theme colour stays the theme slot, with its
  lighter/darker variant) -- the element needs a solid `fill`; `{el, style: "pulse"}` pulses it once
  (no fill needed). One element or a list.
- **`dim` / `undim`**: names; a dim makes them 60 % transparent
  (`defaults.dim.amount`) until an `undim` makes them opaque again --
  the servers not chosen, the steps not concerned. A dim of a dimmed or
  hidden element, an undim of one not dimmed fail (`E_SCHEMA`).
- **`send`**: `{el, along: "Connector", reverse?, arrive?, ease?}` (one
  or a list) -- the packet (a pill, a dot and its label grouped, any
  top-level shape, textbox, picture or group) zooms in at the
  connector's start (`reverse`: its end), travels along it (straight,
  elbow or curved; `defaults.move.duration`, 1 s), zooms out at the
  other end, and the arrival plays: `"ripple"` (default) a ring at the
  element that end is glued to (at the end point when glued to
  nothing), `"pulse"` that element pulses (the end must be glued),
  `"none"`. The packet's frame never changes -- it is the label of its
  hop in the static picture. Its path is drawn from the slide as the
  explainer finds it: after moving a packet, a box or a connector of a
  hop in a later apply, run the explainer again with `mode: "replace"`
  (the paths an earlier apply drew do not follow). The step's `highlight`s play when the
  packet arrives. A packet is hidden until its send and after it, and
  may be sent again later (from its connector's start each time). An
  element that is sent is ONLY sent: no `show`, `hide`, `move`,
  `highlight` or `dim` of it in the same explainer, nor in the timeline
  an `append` continues -- no appended send of an element it shows,
  moves or highlights, no appended other action on a packet it sends
  (send a copy instead). One ring per step (`arrive: "pulse"` or `"none"` for the
  other sends of that step).
- **The ring helper.** PowerPoint cannot animate a ring out of nothing:
  pptc adds ONE helper element per sequence -- `PptcRipple` (a
  trigger's: `PptcRipple <trigger>`), a 0.3 in circle without fill in
  `defaults.send.ripple.color` (default `accent2`), OFF the slide,
  right of it (print, PDF and the slide show never show it in place).
  Each ring jumps there, appears with a 3 pt line, grows to 400 % in
  0.6 s and fades out in the second part of the grow -- a clear pulse.
  `state` lists it like any element; leave it alone -- a re-run reuses
  it (in front again), an explainer `replace` without rings removes it, `slide.morph`
  drops it on the copy, and it goes once no ring is left (`anim.clear`,
  `anim.set replace`, `el.rm` of its trigger or packets); after a
  trigger is renamed, the next explainer on its new name renames the
  helper along, and an explainer on a new element under the old name
  gets a helper of its own. pptc knows its helper by name AND make (no
  text, no fill, wholly off the slide): an element of yours named so on
  the slide is never taken for it nor removed, but a send of that
  sequence fails until you rename it -- do not name your own elements
  `PptcRipple`, and leave the helper off the slide.
- **`move`**: `{el, to: {dx, dy}}` (inches) or `{el, to: {x, y}}` (its
  top-left corner) from where its earlier moves left it (appended: also
  those of the existing timeline); `{el, along: "Connector", reverse?}`
  along a straight, elbow or curved connector, from its start
  (`reverse`: from its end). The element's first move along a connector puts its centre
  on that start (its frame changes) -- not when the timeline appended to
  or another sequence of the slide (a button's) already moves it: then
  it crosses from where it is to the start, its frame stays, so the
  other paths still play from the right place; a later one first crosses to the connector's start
  (through the box between two connectors). The path follows the connector as it lies when the op
  applies: place and route first, explain last -- after moving a packet,
  a box or a connector of a hop in a later apply, run the explainer
  again (`mode: "replace"`). One element or a list.
- **`ease`** (on a move or a send, or `defaults.move.ease`): `"smooth"`
  -- the default, PowerPoint's smooth start and smooth end -- or
  `"linear"` (one speed, e.g. a conveyor).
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
  absolute lines and curves (its own moves -- along curved connectors
  too --, PowerPoint's line and curve paths); an element the timeline
  moved on a relative path (e.g. one edited point by point in
  PowerPoint) cannot move in an appended step (`E_SCHEMA`) -- explain
  the sequence anew with `mode: "replace"` (ask first), or leave that
  element's moves out.
- **`on: {click: "Button"}`**: the steps play when the presenter clicks
  that element (an interactive explainer) instead of on the slide's
  clicks.
- **`defaults`**: `show` / `hide` `{effect, dir, duration}` (an entrance
  / exit effect of `pptc help anim`, e.g. `wipe` `dir: "left"`),
  `highlight` `{color, duration}`, `move` `{duration, ease}` (default
  1 s, `smooth`; a send travels as long), `dim` `{amount}` (default 60),
  `send` `{show, hide, ripple: {color}}` (the packet's entrance and
  exit, default `zoom` in / out 0.25 s; the ring's colour).

What stays unchanged: every element (the token's frame excepted when it
first moves along a connector; a packet's never), the slide's other
sequences, an existing timeline with `append`, the other notes
paragraphs. pptc adds one element: the ring helper (above). `el.rm` of
an element takes its effects along; `slide.copy` keeps the explainer;
`slide.morph` drops it on the copy, with its `[n]` and `[Button n]`
notes paragraphs (the copy's other notes paragraphs stay) and its ring
helpers.

Errors
------

- `E_ADDR_NOTFOUND` -- a name the slide does not have (the message names
  the step, `steps[2]`, and lists the available names).
- `E_SCHEMA` -- a show of an element already visible, a hide of a hidden
  one, a highlight, move or dim of a hidden one (show it before or in
  that step), a dim of a dimmed element or an undim of one not dimmed,
  an element shown whole AND by paragraph, a colour highlight on an
  element without a fill (give it one, or use `pulse`), `along` a
  non-connector (or a curve PowerPoint drew another way: route it anew
  with pptc), an appended move of an element the timeline moved on a
  relative path, a sent element in another action (send a copy), a
  packet sent twice in one step, two rings in one step, `arrive:
  "pulse"` at an end glued to nothing, an appended send of an element
  the timeline animates otherwise or an appended other action on a
  packet it sends, another element named `PptcRipple` (rename
  it), an unknown default or item effect (the valid ones are listed), a
  step with only `say`/`wait`, a `say` with a line break; `el.rm` of a
  connector an explainer of the same document moves or sends along
  (remove that step first). An `el.rm` of the element a ring arrives at
  keeps the ring: it plays at the connector's end point then. An `el.rm`
  of a packet takes its rings along -- those an earlier apply wrote too
  -- and the ring helper when no ring is left; its `pulse` arrivals go
  along in the same document (one an earlier apply wrote stays: the box
  still pulses -- run the explainer again with `replace` to drop it).
- `W_ANIM_STATIC` -- see above. `W_MORPH_UNMATCHED` (with `slide.morph`)
  -- an element meant to morph has no partner on the slide before: it
  fades instead; give both the same `!!name` (`el.set rename`).
  `W_MORPH_HIDDEN` -- the Morph slide is hidden (a `slide.morph` copy of
  a hidden slide stays hidden): ask the user whether to show it. Tell the
  user what the warning means for the slide show, in plain words.

Example 1 -- a web request, designed to be watched
--------------------------------------------------

Storyboard (confirmed with the user): 1. the browser sends `GET
/product/42` over the Internet to the load balancer; 2. the load
balancer looks at the load of the three app servers; 3. it picks the
free one (checked; the busy ones dimmed) and passes the request on; 4.
the app server asks the database -- row 42 lights up; 5. one row comes
back, the app server builds the page; 6. `200 OK` travels back to the
browser, the page builds up. End picture: the browser with its URL and
page, the load balancer, three servers with their load bars and the
check, the database with its rows, every hop with its packet as a
label, the timeline of where the time goes. The slide here is 13.33 x
7.5 in; the diagram takes the full width (x 0.5-12.83 in) between the
title and y 6.7 in -- take your content area from `tpl describe`.

```json
{ "ops": [
  { "op": "slide.add", "layout": "Title Only", "ref": "web",
    "placeholders": { "title": { "text": "How a web request travels" } },
    "notes": "One click in the browser, four stations, 125 ms." },
  { "op": "el.add", "slide": "$web", "elements": [
    { "type": "shape", "shape": "rect", "name": "Browser", "frame": { "x": 0.5, "y": 3.0, "w": 3.0, "h": 2.4 }, "fill": "F2F2F2", "border": "A6A6A6" },
    { "type": "shape", "shape": "rect", "name": "Url", "frame": { "x": 0.6, "y": 3.1, "w": 2.8, "h": 0.4 }, "text": "shop.example/product/42", "fill": "FFFFFF", "border": "BFBFBF", "fontSize": 12 },
    { "type": "shape", "shape": "rect", "name": "PageHead", "frame": { "x": 0.6, "y": 3.6, "w": 2.8, "h": 0.4 }, "text": "Product 42", "fill": "accent1", "fontSize": 12 },
    { "type": "shape", "shape": "rect", "name": "Image", "frame": { "x": 0.6, "y": 4.1, "w": 1.2, "h": 1.2 }, "text": "Image", "fill": "D9D9D9", "fontSize": 11 },
    { "type": "textbox", "name": "Price", "frame": { "x": 1.95, "y": 4.15, "w": 1.45, "h": 0.5 }, "text": [ { "text": "$19.90", "bold": true, "size": 18 } ] },
    { "type": "shape", "shape": "roundRect", "name": "Balancer", "frame": { "x": 4.6, "y": 1.85, "w": 2.0, "h": 0.8 }, "text": "Load balancer", "fill": "accent1", "fontSize": 14 },
    { "type": "shape", "shape": "roundRect", "name": "App1", "frame": { "x": 7.7, "y": 1.85, "w": 2.0, "h": 0.7 }, "text": "App server 1", "fill": "accent1", "fontSize": 14 },
    { "type": "shape", "shape": "rect", "name": "Load1", "frame": { "x": 7.7, "y": 2.61, "w": 1.7, "h": 0.3 }, "text": "85 %", "fill": "C0504D", "fontSize": 12 },
    { "type": "shape", "shape": "roundRect", "name": "App2", "frame": { "x": 7.7, "y": 3.05, "w": 2.0, "h": 0.7 }, "text": "App server 2", "fill": "accent1", "fontSize": 14 },
    { "type": "shape", "shape": "rect", "name": "Load2", "frame": { "x": 7.7, "y": 3.81, "w": 0.6, "h": 0.3 }, "text": "30 %", "fill": "9BBB59", "fontSize": 12 },
    { "type": "shape", "shape": "roundRect", "name": "App3", "frame": { "x": 7.7, "y": 4.25, "w": 2.0, "h": 0.7 }, "text": "App server 3", "fill": "accent1", "fontSize": 14 },
    { "type": "shape", "shape": "rect", "name": "Load3", "frame": { "x": 7.7, "y": 5.01, "w": 1.6, "h": 0.3 }, "text": "80 %", "fill": "C0504D", "fontSize": 12 },
    { "type": "shape", "shape": "ellipse", "name": "Check", "frame": { "x": 9.5, "y": 2.85, "w": 0.42, "h": 0.42 }, "text": "✓", "fill": "9BBB59", "fontSize": 14, "margin": 0 },
    { "type": "shape", "shape": "roundRect", "name": "DB", "frame": { "x": 10.73, "y": 2.6, "w": 2.1, "h": 0.55 }, "text": "Database", "fill": "accent1", "fontSize": 14 },
    { "type": "shape", "shape": "rect", "name": "Row41", "frame": { "x": 10.73, "y": 3.25, "w": 2.1, "h": 0.36 }, "text": "41 · Mug", "fill": "F2F2F2", "fontSize": 12 },
    { "type": "shape", "shape": "rect", "name": "Row42", "frame": { "x": 10.73, "y": 3.67, "w": 2.1, "h": 0.36 }, "text": "42 · Lamp", "fill": "F2F2F2", "fontSize": 12 },
    { "type": "connector", "name": "Internet", "from": { "el": "Browser", "side": "top" }, "to": { "el": "Balancer", "side": "left" }, "route": "curved", "endArrow": "triangle" },
    { "type": "connector", "name": "To1", "from": { "el": "Balancer", "side": "right" }, "to": { "el": "App1", "side": "left" }, "route": "elbow", "endArrow": "triangle" },
    { "type": "connector", "name": "To2", "from": { "el": "Balancer", "side": "right" }, "to": { "el": "App2", "side": "left" }, "route": "elbow", "endArrow": "triangle" },
    { "type": "connector", "name": "To3", "from": { "el": "Balancer", "side": "right" }, "to": { "el": "App3", "side": "left" }, "route": "elbow", "endArrow": "triangle" },
    { "type": "connector", "name": "Query", "from": { "el": "App2", "side": "right" }, "to": { "el": "DB", "side": "left" }, "route": "elbow", "endArrow": "triangle" },
    { "type": "shape", "shape": "roundRect", "name": "Get1", "frame": { "x": 0.5, "y": 1.85, "w": 2.0, "h": 0.4 }, "text": [ { "text": "GET /product/42", "bold": true } ], "fill": "accent2", "fontSize": 12, "margin": [ 0.1, 0.03, 0.1, 0.03 ] },
    { "type": "shape", "shape": "roundRect", "name": "Get2", "frame": { "x": 5.0, "y": 2.95, "w": 2.0, "h": 0.4 }, "text": [ { "text": "GET /product/42", "bold": true } ], "fill": "accent2", "fontSize": 12, "margin": [ 0.1, 0.03, 0.1, 0.03 ] },
    { "type": "shape", "shape": "roundRect", "name": "Sql", "frame": { "x": 10.43, "y": 2.1, "w": 2.4, "h": 0.4 }, "text": [ { "text": "SELECT … id = 42", "bold": true } ], "fill": "accent2", "fontSize": 12, "margin": [ 0.1, 0.03, 0.1, 0.03 ] },
    { "type": "shape", "shape": "roundRect", "name": "Row", "frame": { "x": 9.76, "y": 3.55, "w": 0.9, "h": 0.36 }, "text": [ { "text": "1 row", "bold": true } ], "fill": "accent2", "fontSize": 11, "margin": [ 0.1, 0.03, 0.1, 0.03 ] },
    { "type": "shape", "shape": "roundRect", "name": "Ok1", "frame": { "x": 5.8, "y": 3.45, "w": 1.2, "h": 0.4 }, "text": [ { "text": "200 OK", "bold": true } ], "fill": "accent2", "fontSize": 12, "margin": [ 0.1, 0.03, 0.1, 0.03 ] },
    { "type": "shape", "shape": "roundRect", "name": "Ok2", "frame": { "x": 3.1, "y": 2.6, "w": 1.2, "h": 0.36 }, "text": [ { "text": "200 OK", "bold": true } ], "fill": "accent2", "fontSize": 11, "margin": [ 0.1, 0.03, 0.1, 0.03 ] },
    { "type": "textbox", "name": "Total", "frame": { "x": 0.5, "y": 5.5, "w": 6, "h": 0.4 }, "text": [ { "text": "Response time 125 ms", "bold": true, "size": 14 } ] },
    { "type": "shape", "shape": "rect", "name": "T1", "frame": { "x": 0.5, "y": 5.9, "w": 4.8, "h": 0.45 }, "text": "Internet 40 ms", "fill": "accent1", "fontSize": 12 },
    { "type": "shape", "shape": "rect", "name": "T2", "frame": { "x": 5.3, "y": 5.9, "w": 4.3, "h": 0.45 }, "text": "Servers 40 ms", "fill": "7F7F7F", "fontSize": 12 },
    { "type": "shape", "shape": "rect", "name": "T3", "frame": { "x": 9.6, "y": 5.9, "w": 3.23, "h": 0.45 }, "text": "Answer 45 ms", "fill": "accent1", "fontSize": 12 }
  ] },
  { "op": "anim.explain", "slide": "$web", "mode": "replace", "steps": [
    { "send": { "el": "Get1", "along": "Internet" }, "show": [ { "el": "T1", "effect": "wipe", "dir": "left" } ],
      "say": "The browser sends GET /product/42 -- it only knows the load balancer's address." },
    { "show": [ { "el": "Load1", "effect": "wipe", "dir": "left" }, { "el": "Load2", "effect": "wipe", "dir": "left" },
        { "el": "Load3", "effect": "wipe", "dir": "left" } ],
      "say": "The load balancer looks at how busy the three app servers are." },
    { "dim": [ "App1", "Load1", "App3", "Load3" ], "show": [ { "el": "Check", "effect": "zoom" } ],
      "send": { "el": "Get2", "along": "To2" }, "say": "App server 2 is free: it gets the request." },
    { "send": { "el": "Sql", "along": "Query" }, "highlight": { "el": "Row42" },
      "show": [ { "el": "T2", "effect": "wipe", "dir": "left" } ], "say": "It asks the database -- row 42 is the product." },
    { "send": { "el": "Row", "along": "Query", "reverse": true, "arrive": "pulse" },
      "say": "One row comes back; the app server builds the page." },
    { "send": { "el": "Ok1", "along": "To2", "reverse": true }, "undim": [ "App1", "Load1", "App3", "Load3" ],
      "say": "200 OK travels back to the load balancer ..." },
    { "send": { "el": "Ok2", "along": "Internet", "reverse": true }, "show": [ { "el": "T3", "effect": "wipe", "dir": "left" } ], "wait": 0,
      "say": "... over the Internet to the browser ..." },
    { "show": [ { "el": "PageHead", "effect": "wipe", "dir": "top" }, "Image", "Price" ], "wait": 0,
      "say": "... which builds the page: 125 ms after the click." }
  ] } ] }
```

Report: "Click 1: the request GET /product/42 travels the curved Internet
hop from the browser to the load balancer, a ring marks its arrival,
the first timeline bar wipes in. Click 2: the three load bars appear.
Click 3: the two busy servers fade back, a check appears at app server
2 and the request travels there. Click 4: the query reaches the
database and row 42 lights up. Click 5: one row travels back, the app
server pulses. Click 6: 200 OK travels back to the load balancer, then
by itself over the Internet to the browser, and the page builds up.
Without animation the slide shows the whole system with every packet
as the label of its hop, the load bars, the check and the timeline."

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
