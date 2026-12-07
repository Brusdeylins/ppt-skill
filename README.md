<p align="center">
  <img src="https://raw.githubusercontent.com/Brusdeylins/ppt-skill/main/logo.png" alt="pptc logo" width="200"/>
</p>

# pptc

**Deterministic PowerPoint (PPTX) CLI for LLM agents.**

`pptc` creates and edits PowerPoint presentations from the command line --
template-aware, schema-validated and atomic. It is designed to be driven by an
LLM agent (e.g. a Claude Code skill): every command emits exactly one JSON
envelope on stdout, every failure has a stable error code and exit code, and
every write either fully applies or leaves the file byte-identical.

```
$ pptc state deck.pptx --level summary
{
  "ok": true,
  "cmd": "state",
  "file": "/work/deck.pptx",
  "rev": "27d7f5a4ea5a",
  "result": { "slideCount": 4, "slides": [ ... ] }
}
```

## Why

Building PPTX files through ad-hoc scripting is fragile for agents: shell
quoting mangles JSON, slide indices shift when users edit between turns,
half-applied edits corrupt decks, and errors arrive as prose. `pptc` fixes
these structurally:

- **One write path.** All mutations are *ops* in a JSON document, validated as
  a whole (Zod schemas) before the first byte is touched, then applied in one
  atomic write. `--dry-run` is the same pipeline without the write.
- **Stable addressing.** Slides are addressed by their OOXML `sldId`
  (`id:257`), exact title (`title:Agenda`), or a document-local `$ref` --
  not by fragile positions (though `index:N` exists as an escape hatch).
- **Optimistic locking.** `state` returns a `rev` token; `apply --rev` (or
  `expectRev` in the document) fails with exit 6 when the deck changed
  underneath.
- **Templates as data.** `tpl describe` turns any `.potx`/`.pptx` into an
  LLM-readable description: per layout an ASCII minimap, semantic positions
  ("left column, full height"), text capacities and image aspect ratios --
  derived generically from the OOXML geometry, no template-specific code.
- **Typed failures.** Exit codes per error class, machine-readable
  `error.code`, and Zod issue paths in `error.details` for self-correction.
- **Self-checked writes.** Before the atomic write every apply checks its
  own output: `verify` (no new PowerPoint repair trigger), the content
  guard (a touched slide changed only as the ops asked) and the byte
  guard (every part of an untouched slide keeps every byte). A finding
  fails with `E_INTEGRITY` and nothing is written.
- **Deterministic.** The same input deck and ops document write the same
  part content (ids, part names, chart colours, a copy's creation id).
  Four things are unique by nature instead: the `-<uuid>` suffix of a
  generated element's name (addresses match the name before it), a
  review comment's GUID and creation time, and the GUID of a comment
  author new to the deck (`ppt/authors.xml`).

## Installation

```
npm install -g @brusdeylins/pptc
pptc --version
```

Or without installing: `npx @brusdeylins/pptc ...`. Requires Node.js >= 20.

pptc runs on macOS, Windows and Linux (CI runs lint, the test suite and
a smoke apply of the built bundle on all three). It is one self-contained
bundle that loads nothing from outside at runtime: no network access, no
update check, the animation and transition catalogues are built in.

## The PowerPoint Skill (Claude Code plugin)

This repository also ships **`ppt`**, a Claude Code skill built on
pptc. It turns Claude Code into a presentation engineer: template-aware
deck building with an outline-first workflow, content guardrails (action
titles, capacity-checked text, speaker notes, footer rules) and
color-faithful image prompts written onto picture placeholders --
overlay-aware, so covered regions become negative space.

A companion skill, **`ppt-prepare`**, plans the *content* first (story,
MECE arguments, headline titles, a per-slide plan) and hands the approved
plan to `ppt`.

```
/plugin marketplace add Brusdeylins/ppt-skill
/plugin install ppt@ppt-skill
```

No further setup: the plugin bundles its own pptc build
(`skills/ppt/scripts/pptc.mjs`) and a neutral fallback template;
the plugin-root `bin/` puts a `pptc` command on the Bash tool's PATH
while the plugin is enabled. The public plugin ships only a neutral
default template; point the skill at any external `.potx`/`.pptx`
(optionally with a `<name>.md` sidecar for template-specific knowledge) --
in-house distributions with company templates live in a downstream
company repo, not here. Deck-level settings
(language, image style, ...) persist as **custom document properties inside the
`.pptx`**, so the deck is self-describing -- hand it to someone else and the
skill reads its setup straight back, no side file.

The skill definitions live in
[`plugin/skills/ppt/SKILL.md`](plugin/skills/ppt/SKILL.md) and
[`plugin/skills/ppt-prepare/SKILL.md`](plugin/skills/ppt-prepare/SKILL.md);
both import the shared [`plugin/meta/control.md`](plugin/meta/control.md)
(control tags, step banners, progress task list, the Asking-the-User
dialog, stage gate) -- one file for all skills of the plugin.

### Use it in the Claude app (desktop / claude.ai)

Not a developer? The Claude app installs the same plugin from this repo:
**Settings → Plugins → Add → "Add marketplace"**, enter
`Brusdeylins/ppt-skill`, then install the **ppt** plugin. No clone, no
`npm` -- the bundled pptc is self-contained. Alternatively, every
[GitHub release](https://github.com/Brusdeylins/ppt-skill/releases)
carries the skills as ZIPs: `ppt.zip` and `ppt-prepare.zip` (one skill
folder each, the shared `control.md` inlined) to upload as custom skills
in the Claude app, and `ppt-skills-<version>.zip` (both skills with
`meta/control.md`, in the plugin layout) for marketplace owners who
vendor the skills into a plugin of their own.

**Handing the plan from `ppt-prepare` to `ppt` when files are not
shared.** On hosts where each skill run has its own sandbox (no shared
filesystem), `ppt` cannot see a file `ppt-prepare` wrote to disk.
`ppt-prepare` produces a **single** file -- `<deck>-plan.md`, with the deck
setup in its header (no separate sidecar) -- so when you switch to `ppt`,
just **download that one plan file and attach/upload it** (ideally in the
same conversation). `ppt` reads its setup straight from the plan.

## Quick Start

```bash
# 1. understand the template (the LLM picks layouts from this)
pptc tpl describe corporate.potx

# 2. create a deck and build it in one run
pptc new deck.pptx --template corporate.potx --ops @ops.json

# 3. read the truth back
pptc state deck.pptx --level full
```

`ops.json`:

```json
{
  "ops": [
    { "op": "slide.add", "ref": "intro", "layout": 0,
      "placeholders": {
        "title":    { "text": "My Talk" },
        "subtitle": { "text": "Subtitle" }
      },
      "notes": "Welcome the audience." },
    { "op": "slide.add", "layout": "Title Only",
      "placeholders": { "title": { "text": "Figures" } } },
    { "op": "el.add", "slide": "title:Figures", "elements": [
      { "type": "chart", "frame": { "x": 0.7, "y": 1.9, "w": 12, "h": 4.7 },
        "data": { "type": "column", "categories": ["Q1", "Q2"],
                  "series": [{ "name": "Revenue", "values": [10, 14] }] } }
    ] },
    { "op": "slide.move", "slide": "$intro", "to": 0 }
  ]
}
```

Small fixes need no JSON file:

```bash
pptc text deck.pptx --slide title:Figures --ph title "Figures 2026"
pptc note deck.pptx --slide id:257 "New speaker notes"
pptc rm   deck.pptx --slide index:3
pptc apply deck.pptx -e '{"op":"slide.move","slide":"id:257","to":1}'
```

## Command Reference

Every command prints exactly one JSON envelope on stdout (see
[Envelope & Exit Codes](#envelope--exit-codes)).

**Slide selectors** (everywhere a `SEL` appears): `id:N` (canonical OOXML
`sldId`, survives reordering) · `title:...` (exact title, must be unique) ·
`index:N` or bare digits (positional escape hatch) · `$ref` (a slide created
earlier in the same ops document).

**Payloads:** `--ops @file.json` reads a file, `--ops -` reads stdin, `-e`
(`--expr`) takes one inline op. Agents should write the file with their editor tool and
pass `@file` -- that removes shell quoting from the threat model.

**Human console:** `--plain` on the read commands (`help`, `state`,
`tpl list`, `tpl describe`, `tpl validate`) prints readable text instead of
the JSON envelope (whose strings escape newlines as `\n`). Agents should
stick to the envelope; write commands are envelope-only by design.

```bash
pptc --help                          # overview, plain text
pptc apply --help                    # any command in detail (options explained)
pptc help ops --plain                # the write API: ops document anatomy
pptc help anim --plain               # animations and the effect catalogue
pptc help transitions --plain        # slide transitions, Morph and the catalogue
pptc help selectors --plain          # slide addressing
pptc state deck.pptx --plain         # readable slide list
pptc tpl describe corp.potx --plain  # readable template description
```

### Read templates

#### `pptc tpl list <dir> [--plain]`

Inventory of all `.potx`/`.pptx` files in a directory, sorted, each with a
`sidecar` flag telling whether a human-curated `<name>.md` companion file
exists next to it.

#### `pptc tpl describe <tpl> [--layout SEL] [--format text|json] [--plain]`

The LLM-facing template description. For every layout: an ASCII minimap of
the placeholder geometry, semantic positions ("left column, full height"),
text capacities (`~N lines of ~M chars`), image aspect ratios, overlay
warnings for picture placeholders and a suitability hint -- all derived
generically from OOXML geometry. A sidecar
`<tpl>.md` (template-specific notes: layout roles, footer pattern, design
constraints) is included verbatim in the header.

- `--layout SEL` -- restrict to one layout (zero-based index or exact name)
- `--format json` -- return the raw `TemplateInfo` data instead of Markdown
- `--plain` -- print the Markdown directly WITHOUT the JSON envelope
  (human console use; agents should stick to the envelope)

#### `pptc tpl inspect <tpl> [--layout SEL]`

The precise machine model: slide size, theme fonts, the full theme color map
(`dk1`, `lt1`, `accent1`..`accent6`, ... as `RRGGBB`), and per layout every
placeholder with OOXML `idx`, kind, shape name, frame (inches) and text
capacity. Picture placeholders carry `overlays`: which text shapes sit on
top of the image and where (region relative to the image, e.g. "bottom
area, left part") -- so image prompts can keep those regions as negative
space. Use this when you need exact values; use `describe` when an LLM
should pick layouts.

#### `pptc tpl validate <tpl> [--plain]`

Checks a template against pptc's expectations (layouts present, notes master
for speaker notes, a title and fillable placeholders per layout, unique
placeholder names, ...). Reports `issues` with severities (`warn`,
`fail`) and `status` `ok`/`warn`; a `fail`-grade issue fails with
`E_LINT` (exit 7).

### Read decks

#### `pptc state <deck> [--slide SEL] [--level summary|text|full] [--plain]`

The deck read model and the **`rev` token** for optimistic locking. The
result carries the `slideSize` (inches), the `slideCount`, the deck's
custom document properties (`customProps` -- what `meta.props` stored,
the deck's self-describing memory) and the `slides`.

- `--level summary` -- ids, indices, titles, layout names and indices,
  the number of shapes, `hasNotes`, `hidden:
  true` on every hidden slide ("Hide Slide"; preserved across `apply`),
  the `transition` of a slide that has one, by its type (`"fade"`), and
  the number of its review `comments`
- `--level text` (default) -- plus all placeholder texts and notes (a
  group child's text with its `path`), the review `comments` of each
  slide (see [Review comments](#review-comments)), each slide's `transition` in the
  form the `transition` field takes it (see
  [Transitions and Morph](#transitions-and-morph)), and
  each slide's `section` (with the deck's `sections` in order) when the
  deck has sections
- `--level full` -- plus every shape, listed back to front (the stacking
  order), with geometry and styling: type,
  name, `frame`, text, table cells + column widths (`colWidths`) + row
  heights (`rowHeights`; `0` is an automatic row PowerPoint fits to its
  text -- its frame does not grow with the rows an `el.set` adds), merged
  cells (`merges`: row, col, rowspan, colspan; covered cells read as `""`),
  vertical cell text (`cellTextDirections`), a header row
  (`headerRow: true`), the table `style` (name of a built-in or deck
  style, else its GUID), the style options that are on (`banding`) and
  the cells with a fill of their own (`cellFills`: row, col, fill,
  `transparency`), autoshape
  preset/fill (with its `transparency`; a gradient as `{gradient}`)/border
  (solid or a gradient)/font, the design fields `shadow`, `glow` and a
  rounded shape's `radius`, a connector's gradient line (`border`), the `textDirection`, `valign` and `margin` of a
  text body, the `rotation`, `altText` and `title` of a shape, its click
  target (`hyperlink`: URL or `slide:id:N`), connector
  `startArrow`/`endArrow`, the outline's `dash` (when not solid), a
  connector's glue (`from`/`to`: `{el, side}` -- `el` the element's name,
  a group child's path; `site` instead of `side` for a connection site
  that is no side's) and path (`route`: `straight`, `elbow`, `curved`), a
  group's `children` (each with its `path` -- `["Group", "Child"]` -- and
  its `frame` on the slide: the groups' scaling and offsets applied; a
  mirrored group reads `flipH`/`flipV`), the text language (`lang`), a picture's media
  file name (`image`), a chart's data (`chart`: `type`, `categories`,
  `series` with `name` and `values` -- `x`/`y`/`size` on scatter/bubble
  --, as its part caches them; `multiLevel: true` for multi-level
  categories), a SmartArt graphic's `smartArt` (`layout`, `nodes` with
  `text` and `level`), and -- for a body with explicit run formatting or
  links -- its `paragraphs`/`runs` (per-run font, size, bold, italic,
  underline, strike, superscript/subscript, color, highlight, hyperlink, `lang`
  where a run's language differs from the shape's `lang`, `charSpacing`,
  `caps`; per paragraph bullet, spacing, `indent`, `firstLine` and `tabs`
  -- a bullet's standard hanging indent is left out --, round-tripping
  into `slide.fill`), the text `columns` and `columnGap` of a body, the
  `dateFormat` of a shape showing an updating date (the date
  placeholder; a fixed date is plain text), formatted speaker notes as
  `notesParagraphs` next to the plain `notes` (also on the text level;
  there a bullet or a level is formatting too) -- enough to recreate or edit a styled table, diagram or
  code block without touching the raw XML; the slide's own `background`
  in the form the fill field takes it; and the slide's `animations`
  (`main`, `triggers: [{ click, steps }]`) in the form `anim.set` takes
  them (see [Animations](#animations)) and its `transition`. Colors read as RRGGBB, theme
  colors resolved against the slide's master theme and color map, a
  theme color variant (PowerPoint's lighter/darker: `lumMod`/`lumOff`,
  `tint`, `shade`) as the color it shows. A date placeholder reads the
  text its date field last showed (often an old date): PowerPoint shows
  the current date in the layout's format when the deck opens; set
  another format or a fixed date with the fill field `date`.
  `--level full` also lists the deck's table styles (`tableStyles`:
  `default` -- the style PowerPoint gives new tables -- and the styles
  the deck `defined` in `ppt/tableStyles.xml`)
- `--slide SEL` -- restrict to one slide
- `--plain` -- a readable slide list instead of the JSON envelope

Read-before-write protocol: take `rev` from here and pass it to
`apply --rev` (or `expectRev` in the ops document).

### Verify decks

#### `pptc verify <deck> [--strict]`

Checks a finished deck against every known PowerPoint **"repair" trigger**.
`apply` already self-verifies
its own output before writing, so a freshly built deck is clean by construction;
run `verify` as an explicit gate after a build, or on any `.pptx` whose origin
you do not control.

| Area | Checks |
|---|---|
| package | every XML part well-formed; `[Content_Types].xml` present, every part with a content type, no override for a missing part or twice; no orphan part (charts, embeddings, media, SmartArt diagrams and drawings, comments, tags, ink, ActiveX, theme overrides) |
| parts | no duplicate shape id on a slide, no duplicate or dead relationship, no reference to a missing relationship, no animation of a missing shape |
| slide list | every `sldId` resolves to a slide part, no slide listed twice, no `sldId` twice, no slide relationship or slide part outside the list, schema order of `presentation.xml`, no section naming a removed slide |
| properties | `docProps/app.xml` slide count and title list match the deck |
| notes | every notes part belongs to its slide, none shared by two slides |
| animations | every time node id once, every build entry with its effect, every effect on a paragraph, series or category names one its shape has |
| transitions | at most one per slide, in schema order; an `mc:AlternateContent` holding it has one in each branch and declares the prefixes its choice requires; a slide's `mc:Ignorable` prefixes are declared |
| comments | every comment names an author of the authors part, its id once in the deck, the slide's extension list names its comment part |

Inside `apply` one more rule holds: a media file kept under its name
keeps its bytes.

- `result.ok` -- `true` when there are no findings
- `result.findings` -- the repair triggers as readable `part: finding`
  lines (empty when clean)
- `--strict` -- any finding is a hard failure (exit 8) instead of a report

### Write decks

#### `pptc new <deck> --template <tpl> [--force] [--ops @file] [--strict] [--min-font-pt N]`

Creates a valid, zero-slide deck carrying the template's masters, layouts and
theme (the template's example slides, notes and sections are stripped; the
deck opens in normal view). Refuses to overwrite an existing file unless
`--force` is given. With `--ops` the deck is built in the same run (same
semantics as `apply`, also `--strict` and `--min-font-pt`).

#### `pptc apply <deck> (--ops @file|- | -e '<op>') [--template <tpl>] [--dry-run] [--strict] [--min-font-pt N] [--rev R] [--out F]`

The single write path. Validates and plans the **whole** ops document first
(schema, every selector, capacity lint), then applies everything in one
atomic write -- or nothing (`failedAt` in the error tells which op failed).

- `--ops @file` / `--ops -` / `-e '<op-json>'` -- exactly one of these
- `--template <tpl>` -- not needed on an existing deck: `slide.add` uses the
  deck's own embedded layouts. A template whose layouts differ from the
  deck's (another design or version) fails with `E_TEMPLATE`.
- `--dry-run` -- full validation and planning, no write; warnings included
- `--strict` -- lint warnings become exit 7: `W_TEXT_OVERFLOW` (planned
  text exceeds the placeholder capacity -- shorten or split),
  `W_ELEMENT_OVERLAP` (an `el.add` or moved element covers a text-bearing
  shape, incl. the footer/slide-number area -- reposition it; see the
  overlap lint below for what counts), `W_FONT_TOO_SMALL` (an explicit run/element font is below the
  readable minimum -- enlarge it), `W_OFF_GUIDE` (on a template with
  drawing guides, an `el.add` or moved element leaves the content area or
  has an edge near but not on a content-area edge -- snap the named edge
  to the given position; see the guide lint below) and `W_OFF_SLIDE` (an
  `el.set` that adds rows or columns to a table pushes it past the slide's
  edge -- narrow it, remove rows or columns, or move it),
  `W_CONNECTOR_UNGLUED` (an `el.rm` removed an element connectors are
  glued to: they keep their place, unglued at that end -- remove or
  rebuild them) and `W_CONNECTOR_UNROUTED` (an end of a connector glued
  in PowerPoint moved, but it is glued to a geometry whose connection
  sites pptc does not know: it keeps its place -- tell the user) and
  `W_ANIM_STATIC` (an element an exit effect hides lies over the text of
  another one: the static picture -- print, PDF, a viewer without
  animations -- shows the element, not the text; keep the end picture
  complete: move it off the text, or let the text enter instead; or an
  `anim.explain` move ends over text and the element stays: the slide
  show's end picture hides it -- over the estimated box of the text, not
  the frame around it, so a token ending on a box's edge beside its
  label or one a later step hides is fine; a move along a connector is
  checked when the apply runs, on the routed connector, not under
  `--dry-run`; under `--strict` it fails the apply before anything is
  written) and `W_ANIM_DROPPED` (an `el.set` text, `slide.fill` text or
  `el.set` data left an element fewer paragraphs, series or categories
  than its effects animate: the effects on the lost ones went with them
  -- animate it anew if it should still build; an effect that played
  with a click that went starts on click now, as when PowerPoint's
  Animation Pane deletes a click's first effect, and the message names
  it -- re-time it with `anim.set` if it should play with another click;
  under `--strict` clear or set its animation in the same document) and
  `W_MORPH_HIDDEN` (a slide the document gives a Morph transition is
  hidden -- e.g. the copy `slide.morph` makes of a hidden slide, which
  stays hidden like its source: the slide show skips it, its Morph never
  plays; show it with `slide.fill` `hidden: false` when it should) and
  `W_MORPH_UNMATCHED` (on a slide the document gives a Morph transition,
  an element meant to morph has no partner on the slide before it: a
  `!!` name without its twin, a `!!` name twice, or an element whose name
  -- as ops address it -- the other slide leaves unmatched under another
  full name or type; it fades instead of morphing -- name both `!!name`
  with `el.set rename`). Not escalated, since it is found during
  the write: `W_REPAIRED` (the input deck carried PowerPoint repair
  triggers on a slide or a layout -- duplicate shape ids, dead or duplicate
  relationships, references to missing relationships, animations of
  missing shapes, a shared notes part, review comments with the GUID of
  an earlier slide's comment (as pptc 1.2's slide copies left them: they
  get fresh GUIDs, the copy a creation id of its own when it carried its
  source's, its comments' slide monikers naming it; rule `comment-id`) -- and pptc repaired it, naming what it removed; the deck is written,
  tell the user) and `W_INPUT_DEFECT` (the input deck carries repair
  triggers pptc cannot repair, e.g. a slide listed twice; they stay as
  they were, only triggers pptc itself would add block the write), and
  `W_REPLACE_SKIPPED` (a `text.replace` found its text in a chart -- or
  in a SmartArt data part no graphic of the slide shows -- of a targeted
  slide, which it leaves as it is -- the message names the slide and
  part; tell the user) and `W_CHART_WORKBOOK` (an
  `el.set` `data` changed a chart whose embedded workbook pptc cannot
  rewrite -- linked from another file, unreadable, or not one table: the
  chart shows the new data, the workbook keeps the old one, which
  PowerPoint's *Edit Data* would bring back; tell the user). Content
  of a slide that would vanish, move or change although no op asked for it
  fails with `E_INTEGRITY`
- `--min-font-pt N` -- readability floor for explicit font sizes (default
  `8`); runs or `el.add`/`el.set` elements below `N` raise
  `W_FONT_TOO_SMALL`. `0` disables the check. Footer/slide-number/date
  placeholders and prompt boxes are always exempt. The floor is a pure
  legibility backstop: font sizes themselves come from the template
  (`tpl inspect` reports each placeholder's size), never from pptc. Also
  accepted by `new` and the quick-edit commands
- `result.rerouted` -- the glued connectors the apply routes anew
  because an end moved, per output slide: `{ "index": 0, "id": 256,
  "connectors": [ "Pfeil", "Bogen" ] }` (also on `--dry-run`, `id` null
  for a slide the apply creates)
- `result.morph` -- per slide the document gives a Morph transition (also
  on `--dry-run`): `{ "index": 3, "id": 260, "by": "object", "pairs": [
  { "from": "Box", "to": "Box", "match": "name" } ], "fadeOut": [ "Alt" ],
  "fadeIn": [ "Neu" ] }` -- the elements it morphs from the slide before
  it (`match`: `!!`, `name` or `content`; a chart pair `crossfade: true`),
  those that fade out and those that fade in (see
  [Transitions and Morph](#transitions-and-morph))
- `--rev R` -- optimistic lock: fail with exit 6 unless the deck still has
  revision `R` (alternative: `expectRev` inside the document)
- `--out F` -- write the result to a new file, leave the input untouched

### Micro edits (no JSON document needed)

Each compiles to `slide.fill`/`slide.rm`/`slide.move` ops -- one, or for
`footer` without `--slide` one per slide -- and runs through the same
validated, atomic apply path. All of them accept `--rev R`, `--strict`,
`--dry-run` and `--min-font-pt N`.

#### `pptc text <deck> --slide SEL [--ph KEY] [--append] "text"`

Set placeholder text. `--ph` takes a placeholder key (default `title`);
`--append` appends instead of replacing.

#### `pptc note <deck> --slide SEL "speaker notes"`

Set the slide's speaker notes. An existing notes page keeps everything but
the text of its notes body; a new one is built from the notes master
(slide image, notes body, slide number), as PowerPoint does.

#### `pptc footer <deck> [--slide SEL] ["footer text"] [--number] [--date]`

Set the footer of one slide -- or, without `--slide`, of **every** slide.
Works by cloning the layout's footer placeholder; layouts without one
(typically title/closing layouts) are skipped silently -- a footer the
slide has of its own then takes the text. `--number` and
`--date` show the slide number and the date as well (the layout's
slide-number and date placeholders with their fields); with one of them
the text may be omitted.

#### `pptc rm <deck> --slide SEL`

Remove a slide.

#### `pptc move <deck> --slide SEL --to N`

Move a slide to zero-based position `N`.

### Self-description

#### `pptc schema [op|document]`

JSON Schema of one op (e.g. `pptc schema slide.fill`) or of the whole ops
document -- generated from the validating Zod schemas, so it is always
authoritative. Without argument: the list of op names.

#### `pptc help [command|ops|anim|transitions|selectors] [--plain]` / `pptc --version`

Usage summary, or the detailed help of a command or topic: `ops` (the
write API), `anim` (animations, `anim.explain` and the effect catalogue),
`transitions` (transitions, Morph and the transition catalogue),
`selectors` (slide addressing). `pptc <command> --help` (or `-h`) prints
a command's help as plain text. `--version` returns the version
envelope.

**Placeholder keys** in `slide.fill`/`text`: the OOXML `idx` (`"13"`), or
semantic keys resolved against the layout: `"title"`, `"subtitle"`,
`"body"`, `"image"`, `"image:14"`, `"text:13"`.

## The Ops Document (the write API)

Reading is done with commands; **writing is done with data**. Every
mutation -- adding slides, filling placeholders, moving, free elements --
is expressed as one JSON document, the *ops document*, and handed to
`apply` (or `new --ops`). pptc validates the WHOLE document first, then
applies everything in one atomic write, or nothing.

```json
{
  "expectRev": "27d7f5a4ea5a",
  "ops": [
    { "op": "slide.add", "layout": "CONTENT", "ref": "intro",
      "placeholders": { "title": { "text": "My Talk" },
                        "body":  { "text": "Point A\nPoint B" } },
      "notes": "Speaker notes.",
      "footer": "My Talk | 2026" },
    { "op": "slide.move", "slide": "$intro", "to": 0 }
  ]
}
```

Anatomy:

- **`expectRev`** (optional): the `rev` token from `pptc state`. The
  apply fails with exit 6 when the deck changed in between
  (read-before-write protocol). `--rev R` on the command line is the
  same thing.
- **`ops`**: executed in order. Each op carries an `"op"` discriminator
  and addresses slides via selectors (`id:`, `title:`, `$ref`,
  `index:` -- see below).
- **Fill payloads** (`slide.add`/`slide.fill`): `placeholders` maps a
  key (semantic like `"title"`/`"body"`/`"image"`, or the OOXML idx
  like `"13"`) to `{ "text": ... }`, `{ "image": "path.png" }` or
  `{ "text": ..., "append": true }`. An image takes the placeholder
  frame by its `fit`: `"crop"` (default) covers the frame and cuts the
  overhang off centered, like PowerPoint; `"contain"` keeps the frame and
  fits the whole image inside it, centered -- the rest of the frame stays
  empty (negative `a:srcRect` insets, PowerPoint's Crop > Fit), so the
  template's placeholder keeps its geometry; `"stretch"` distorts it to the frame (pixel
  sizes are read from PNG, JPEG, GIF, WebP, BMP and SVG; an unknown size
  stretches); with `"crop"`, `focus` names the part of the image that
  stays visible: a keyword (`center` -- the default --, `top`, `bottom`,
  `left`, `right`, `topLeft`, `topRight`, `bottomLeft`, `bottomRight`) or
  a point `{x, y}` of the image (0..1 from its left and top edge) -- the
  overhang is cut so that the point lies as centred as the image allows
  (a face near the top of a portrait photo: `"top"` or `{x: 0.5, y:
  0.2}`). Plus optional `notes` (plain or rich text, see below),
  `footer`,
  `background` -- the slide's own background: `{color}`; a picture
  `{image, fit, focus}` (`fit`: `crop` -- the default -- covers the slide
  and cuts the overhang off at the `focus`, `stretch` distorts it to the
  slide, `tile` repeats it at its own size; a bitmap, not an SVG); a
  gradient `{gradient: {stops: [{color, pos, transparency}], type, angle}}` (two to
  ten stops, theme colours welcome, `pos` in percent -- evenly spaced
  where left out --, `transparency` in percent per stop, `type` `linear` (default, `angle` in degrees, 90:
  top to bottom) or `radial` (from the centre, no `angle`); positions
  must not fall, a `focus` needs `crop` -- else `E_SCHEMA`; a missing
  picture file fails with `E_FILE`, an unknown image type with
  `E_SCHEMA`, both at plan time, also under `--dry-run`); or `"layout"`: the
  slide's own background goes and the layout's shows again; the last
  one of a document counts, a replaced picture goes from the deck when
  nothing else shows it; `state --level full` reads a slide's own
  `background` in that form (colours as RRGGBB, a picture's media file
  name, an off-centre crop's `focus`; a fill pptc does not write reads
  `{other: "theme"}`, `{other: "pattFill"}`, ...) -- and `hidden` (`true` hides the slide -- "Hide Slide" --,
  `false` shows it; omitted keeps the current state), `slideNumber` and
  `date` (`true` clones the layout's slide-number / date placeholder with
  its field and layout content, a picture included -- on a layout
  without one the slide keeps its own, if any, and `el.set` edits apply
  to it --, `false` removes it with that content; omitted keeps
  it as it is; `date: { "format": "datetime4" }` shows an updating date
  in that format -- `datetime1` to `datetime13`, `datetime` the
  language's default; en-US e.g. `datetime1` 12/1/2026, `datetime3` 1
  December 2026, `datetime4` December 1, 2026, `datetime10` 13:30 --,
  `date: { "fixed": "1 December 2026" }` a date that never changes in
  place of the field), `section` (starts a PowerPoint section at
  the slide -- see [Sections](#sections)), `transition` (the slide's
  transition in place of the one it has, `"none"` removes it; omitted
  keeps it -- see [Transitions and Morph](#transitions-and-morph)). Text accepts plain
  strings (`\n` = new paragraph, `\v` -- a vertical tab -- a line break
  inside the paragraph, as PowerPoint writes it) or rich text (runs with
  bold/italic/color/size, bullet levels).
- **Rich text**: a paragraph is `{ "text": ... }` or `{ "runs": [...] }`
  with `level` (0-8), `alignment` (`left`, `center`, `right`,
  `justify`), `bullet` (`true`, `"number"` for 1. 2. 3.,
  `false`; in placeholders `true` keeps the placeholder's own bullet
  style where its level shows one, else -- a subtitle, a caption, a
  textbox, shape or table cell -- it writes a bullet `•` with a hanging
  indent), `spaceBefore`/`spaceAfter` (pt), `lineSpacing`
  (a multiple, `1.5`), `indent` (the left indent in inches, PowerPoint's
  "Before text"), `firstLine` (inches against `indent`: positive indents
  the first line, negative hangs it) and `tabs` (`[{ "pos": 2, "align":
  "decimal" }]`: inches from the box's left edge, `left`, `center`,
  `right`, `decimal`; a tab character jumps to the next stop); a run
  takes `bold`, `italic`, `underline`, `strike`,
  `superscript`, `subscript`, `size`, `font`, `color` -- or `gradient`
  (the text filled with a gradient, `{stops, type, angle}` as for fills;
  not both: `E_SCHEMA`) --, `highlight`,
  `hyperlink` (see *Links*), `lang`, `charSpacing` (pt: positive spreads
  the letters, negative condenses them) and `caps` (`all`, `small`;
  `none` undoes inherited capitals) (character fields given on a
  paragraph apply to its runs that do not set them -- `{ "size": 28,
  "runs": [...] }` sizes every run without a size of its own -- and to a
  paragraph without runs). `font` takes a typeface name or a
  theme font: `+mj-lt` (the theme's heading font), `+mn-lt` (its body
  font) -- the text then follows the template's fonts. The same vocabulary works in
  `slide.fill`, `el.set`, `el.add` and the speaker `notes` (formatted
  notes: bold, colour, bullets, levels -- plain notes stay plain). A
  textbox or shape (`el.add`) and a placeholder, textbox or shape
  (`el.set`) take `columns` (1-16 text columns; 1 is one again) and
  `columnGap` (inches). A `\v` in a text is a line break
  inside its paragraph (`a:br`); `state` reads a line break back as `\v`.
  Characters a PowerPoint file cannot store (control characters but tab,
  line feed and carriage return; `\v` outside text) fail with `E_SCHEMA`
  naming the field. Text without a `color` takes the template's color
  (`el.add` included) -- on an `el.add` fill (textbox, shape, table cell,
  header or alternating row) the theme's `dk1` or `lt1`, whichever
  contrasts more with the fill (a transparent fill as it shows over the
  background `bg1`). An `el.set` `fill` keeps the text's color: give
  `fontColor` with a new fill the text must contrast with. There is no shrink-to-fit: text that overflows is
  shortened or split (`W_TEXT_OVERFLOW`); replaced text drops the shrink
  scale PowerPoint had computed for the old one.
- **Links**: `hyperlink` -- on a run, and on a `textbox`, `shape` or
  `image` as the click target of the whole element (`el.add`, `el.set`)
  -- takes a URL or a slide link `slide:SEL`: `slide:$ref`,
  `slide:id:256`, `slide:title:Agenda`, `slide:index:2`. A slide link is a
  jump to that slide (a slide relationship with
  `ppaction://hlinksldjump`); its target is resolved after the whole
  document, so slides added later in it count, moved slides stay the
  target, and a target that does not exist then fails with
  `E_ADDR_NOTFOUND`. When a later apply removes the target, the link goes
  (the text stays); a copied slide keeps its links. `state --level full`
  reads links back as the URL or `slide:id:N`.
- **Colors**: every color field takes a hex value (`"1F4E79"`, `"#1F4E79"`)
  or a theme slot -- `accent1`-`accent6`, `tx1`, `tx2`, `bg1`, `bg2`,
  `dk1`, `lt1`, `dk2`, `lt2`, `hlink`, `folHlink` -- written as a theme reference
  (`a:schemeClr`, no tint/shade), so the element follows the template's
  color scheme. Text takes `tx1`/`tx2`, fills and backgrounds `bg1`/`bg2`
  (they follow the master's color map, so they stay readable on dark
  templates); `dk1`/`lt1`/`dk2`/`lt2` are absolute -- for contrast on
  images. A `fill` takes a `transparency` in percent (`0` opaque - `100`
  invisible; `el.add` textbox, shape and table cell, `el.set`). `state`
  reports colors as RRGGBB (theme colors resolved).
- **Text language**: every run pptc writes carries a `lang` (PowerPoint's
  proofing language). It is the deck language -- the custom property
  `pptcDeckLang` (`meta.props`), else the deck's own default text language,
  else `en-US` -- unless a `textbox`/`shape`/`table` element, a paragraph
  or a run states its own `lang` (e.g. `"de-DE"`). `state --level full`
  reports each shape's `lang`.
- **Authoritative field reference:** `pptc schema <op>` prints the
  exact JSON Schema of any op, `pptc schema document` the whole
  document -- generated from the validating code, never stale.
  `pptc help ops` summarizes all of this on the console.

Recommended agent loop:
`state` → write `ops.json` → `apply --dry-run --strict` → fix findings
→ `apply --rev <rev>`.

## Ops Reference

| Op | Purpose |
|---|---|
| `slide.add` | add a slide from a template layout (`layout`: index or name; optional `ref`, `at`, inline fill) |
| `slide.fill` | fill placeholders (`text`/`image`), `notes`, `footer`, `slideNumber`, `date`, `background`, `hidden` (hide/show), `section`, `transition` of a slide; `layout` changes its layout -- see below |
| `slide.rm` / `slide.move` / `slide.copy` | structure edits: remove (`slide`), move to zero-based `to`, copy right after the source (`ref` names the copy; it keeps the transition, the animations and the comments -- with a creation id and comment GUIDs of its own --, and the copy of a slide planned in the same document keeps its elements' names) |
| `slide.morph` | the next state of a slide for a Morph transition: copy `from` right after it (its animations dropped, with the `[n]` notes paragraphs an `anim.explain` wrote of them), apply `changes` (`el.add`/`el.set`/`el.rm` payloads without `slide`) to the copy, give it the Morph transition (`by`, `duration` default 1 s, `advance`); `ref` names the copy -- see [Transitions and Morph](#transitions-and-morph) |
| `el.add` | add free elements: `textbox`, `table`, `chart`, `shape`, `image`, `connector` -- all share `frame: {x,y,w,h}` in inches (see below) |
| `el.set` / `el.rm` | change / remove an element by shape name in place; matches exactly or as prefix of the engine's UUID-suffixed names (`Kasten` matches `Kasten-1d22c8b0-...`), and also targets elements generated earlier in the same ops document and the placeholders of slides added in it (`PptcPh-<idx>`); a group's child by its path (`"name": ["Gruppe", "Kind"]`, nested groups one name per level, as `state --level full` lists them); `el.set` takes text, frame, style, border dash, alt text, image, table cells, rows, columns, style and style options, chart data, the stacking order, a new name and text columns (`columns`, `columnGap`) -- see below; `el.rm` removes exactly the element's animation effects and build entries (the slide's other animations keep their bytes, an emptied timing goes), a group's child (not the last one: remove the group) and the glue of the connectors glued to it (they keep their place, `W_CONNECTOR_UNGLUED`) |
| `text.replace` | find and replace plain text in the whole deck or on one `slide` -- see below |
| `section.rename` / `section.rm` | rename a section (`from`, `to`) / remove one (`name`; its slides join the previous section) -- see below |
| `anim.add` / `anim.set` / `anim.clear` | native PowerPoint animations: append one effect to a slide's main sequence or to the sequence a click on an element starts (`on: {click}`), a sequence's effects as one list (`mode`: `append` or `replace`), remove effects (all, of a sequence, of an element) -- see [Animations](#animations) |
| `el.group` / `el.ungroup` | group two or more elements of one level under a new `name` (`els`: names or group paths) / put a group's children in its place (`el`) -- nothing moves on the slide; see [Groups](#groups) |
| `comment.add` | a review comment (PowerPoint's modern, threaded comments) or a reply on a slide: `author` (required -- the person the comment shows), `initials`, `text`, `replyTo` -- see [Review comments](#review-comments) |
| `anim.explain` | an explainer animation in plain steps -- `show`, `hide` (an item may take an effect of its own), `highlight`, `dim`/`undim`, `move` (by an offset, to a place, along a straight, elbow or curved connector), `send` (a labelled packet along a connector, a ring or a pulse on arrival), `say` (speaker notes), `wait` --, one click per step, expanded into the effects `anim.set` writes, motion smooth or `linear` (`mode`: `append` or `replace`) -- see [Explainer animations](#explainer-animations) |
| `img.prompts` | overlay picture placeholders with visible image-prompt boxes (removable via `el.rm`): `prompts` is one text for every picture placeholder of the `slide`, or a map from placeholder idx to text (`{ "13": "..." }`); a layout without picture placeholders fails with `E_ADDR_NOTFOUND` |
| `meta.props` | document properties: core fields (title, author, subject, keywords, category, comments) and/or arbitrary `custom` name/value pairs stored in the `.pptx` (read back by `state` -- the deck's self-describing memory); only the named custom properties change (as text), every other one stays as it is, whatever its type |

Run `pptc schema <op>` for the authoritative JSON Schema with all fields, or
`pptc schema document` for the whole ops document.

### `el.add` elements

Every element has a `type`, an optional `name` (addresses it in later
`el.set`/`el.rm`), optional `altText` and `title` (accessibility), an
optional `zOrder` (`front` -- the default: on top of the slide's shapes
--, `back`: behind all of them, `forward`/`backward`: placed in front,
then one shape up/down) and -- except connectors -- a
`frame: {x, y, w, h, rotation}` in inches.

- **`textbox`**: `text` (rich text), `fill`, `transparency`, `border`, `borderPt`, `dash`
  (the border's dash style: `solid`, `dash`, `dot`, `dashDot`,
  `longDash`, `longDashDot`, `longDashDotDot`, `sysDash`, `sysDot`,
  `sysDashDot`, `sysDashDotDot`; needs a `border`), `lang`,
  and the text box layout shared with `shape`: `valign`
  (`top`/`middle`/`bottom`), `margin` (inner margin in inches: one value
  or `[left, top, right, bottom]`), `textDirection` (`horizontal`,
  `rotate90`, `rotate270`, `stacked`), `columns` (1-16 text columns) and
  `columnGap` (inches); `hyperlink` (URL or slide link: the click target
  of the whole box); the design fields below, `style` `card`, `glass` or
  `plain`.
- **`shape`**: `shape` -- a preset geometry: basic `rect`, `roundRect`,
  `round1Rect`, `round2SameRect`, `snip1Rect`, `ellipse`, `diamond`,
  `triangle`, `parallelogram`, `trapezoid`, `pentagon`, `hexagon`,
  `octagon`, `plus`, `donut`, `pie`, `blockArc`, `can`, `frame`, `star5`,
  `cloud`, `heart`, `line`; arrows and steps `rightArrow`, `leftArrow`,
  `upArrow`, `downArrow`, `leftRightArrow`, `upDownArrow`,
  `notchedRightArrow`, `curvedRightArrow`, `circularArrow`, `homePlate`,
  `chevron`; callouts and brackets `wedgeRectCallout`,
  `wedgeRoundRectCallout`, `wedgeEllipseCallout`, `leftBracket`,
  `rightBracket`, `leftBrace`, `rightBrace`; flowchart
  `flowChartProcess`, `flowChartDecision`, `flowChartTerminator`,
  `flowChartDocument`, `flowChartPredefinedProcess`,
  `flowChartConnector` (`state` reads it back as `shape`; a `line`
  without `border` takes the connector's default stroke) --, `text`
  (rich text), `fill`, `transparency`, `border`,
  `borderPt`, `dash` (as on a textbox; a `line` takes it without a
  `border`), `fontColor`, `fontSize`, `lang`, `valign`, `margin`,
  `textDirection`, `columns`, `columnGap`, `hyperlink` (e.g. a back
  button to `slide:title:Agenda`); the design fields below, `radius` and
  `style`.
- **`table`**: `data: {headers, rows, style}` (`style`: `headerBg`,
  `headerFg`, `altRowBg`, `fontSize`, `border`, `headerHeight`,
  `rowHeight`); `colWidths` (inches per column, as `state` reports them;
  scaled to `frame.w` when that is given), `colAlign`
  (`left`/`center`/`right` per column), `textDirection` (all cells),
  `lang`. A cell (also a header cell) is a plain value or `{text, bold,
  fill, transparency, color, align, valign, colspan, rowspan, textDirection}` with rich
  `text`; a cell covered by a `colspan`/`rowspan` is left out of its row,
  as in HTML. The header row is bold, white on dark gray (`333333`) unless
  `headerFg`/`headerBg` say otherwise (a `headerBg` without `headerFg`:
  `dk1` or `lt1` by contrast), and is the table's header row (PowerPoint's
  *Header Row*, `state` `headerRow`); body text without a `color` takes
  the template's, on a cell fill or `altRowBg` `dk1` or `lt1` by contrast.
  Rows that do not fill the grid, and `colWidths`/`colAlign`
  of the wrong length, fail with `E_SCHEMA`.
  `style` gives the table a table style: one of PowerPoint's 74 built-in
  styles by name -- `Light Style 1`-`3`, `Medium Style 1`-`4` and `Dark
  Style 1`, each plain or `- Accent 1` to `- Accent 6` (`"Medium Style 2 -
  Accent 1"`), `Themed Style 1`/`2 - Accent 1`-`6`, `Dark Style 2` with
  `- Accent 1/Accent 2`, `3/4`, `5/6`, `No Style, No Grid`, `No Style,
  Table Grid` (also `Table Grid`); case and spacing do not count -- or
  GUID, or a style of the deck's `ppt/tableStyles.xml` by name or GUID
  (`state --level full` lists them); unknown: `E_SCHEMA`. A styled table
  gets none of pptc's own format (no bold white header on dark gray, no
  cell borders): only the fills, colours and borders the payload gives,
  so the style draws the rest. `banding: {firstRow, lastRow, firstCol,
  lastCol, bandRow, bandCol}` sets PowerPoint's *Table Style Options*;
  unless given, `firstRow` follows `headers` and a styled table has
  banded rows (`bandRow`). PowerPoint and LibreOffice draw a built-in
  style from its GUID; pptc copies no definition into the deck.
- **`chart`**: `data: {type, categories, series, title, colors, legend,
  fontSize, labels, axes, stacked, smooth, holeSize}`. `type` is `bar`,
  `barStacked`, `column`, `columnStacked`, `line`, `lineMarkers`, `pie`,
  `doughnut`, `area`, `areaStacked`, `radar`, `scatter` or `bubble`
  (`line` draws the lines alone, `lineMarkers` a circle on every point;
  scatter/bubble series give `x` and `y` -- the same `x` for every series
  -- and bubble `size`). `legend`: `true`/`false` or `top`/`bottom`/
  `left`/`right`. `labels: {value, percent, format, position}` shows data
  labels (values unless only `percent` is asked; percentages on
  pie/doughnut only); `position` is one of `center`, `insideEnd`,
  `insideBase`, `outsideEnd` (bar/column; stacked ones not `outsideEnd`),
  `left`, `right`, `above`, `below` (line/scatter/bubble), `center`,
  `insideEnd`, `outsideEnd`, `bestFit` (pie) -- doughnut, area and radar
  take none. `axes: {x, y}` with `title`, `min`, `max`, `format` (number
  format like `"0%"`); `x` is the category axis (titles only), the x value
  axis on scatter/bubble; pie/doughnut have no axes. `stacked: "percent"`
  stacks bar/column/area series (`area` and `areaStacked`) to 100%, `smooth` smooths line charts,
  `holeSize` (10-90) sizes a doughnut's hole. `colors` (theme slots or
  RRGGBB) colour the series -- a pie's or doughnut's slices -- in order,
  their markers too, and repeat from the first when there are more series
  or slices than colours (the default is a cycle of six); the same
  payload always writes the same chart. Unsupported combinations fail
  with `E_SCHEMA`.
  **Combination charts**: a series of a `column`, `columnStacked`, `line`,
  `lineMarkers`, `area` or `areaStacked` chart may take its own `type`
  (`column`, `columnStacked`, `line`, `area`, `areaStacked`) and
  `axis: "secondary"` -- e.g. revenue as columns and the margin as a line
  on a percent axis of its own. PowerPoint's layout: one chart group per
  type and axis (areas behind columns behind lines), the secondary value
  axis on the right with a hidden category axis of its own; `axes.y2`
  (`title`, `min`, `max`, `format`) formats it, and the data labels of
  its series take its `format` (unless `labels.format` is given). At
  least one series stays on the primary axis; `stacked: "percent"`,
  `axes.y2` without a secondary series and label positions a series type
  does not take fail with `E_SCHEMA`. A line series is drawn as pptc's
  line charts are (2 pt), with circle markers on a `lineMarkers` chart
  only; `el.set` `data` gives a series it turns into a line the markers
  of the chart's lines (none when it has no lines yet).
- **`image`**: `path`, `fit` (`stretch` -- the default --; `crop`:
  covers the frame, cut at the `focus` -- as for picture placeholders,
  default the centre --; `contain`: the frame stays and the whole image
  fits inside it, centered, the rest of the frame empty),
  `hyperlink` (URL or slide link).
- **`connector`**: `from`/`to` -- a point `[x, y]`, or glued to an
  element: `{"el": "Box", "side": "right"}` (`el` a name or a group
  child's path, `side` `top`, `right`, `bottom`, `left` or `auto` -- the
  default: the side facing the other end); `route` (`straight` -- the
  default --, `elbow`, `curved`); `color` (solid or a gradient along the
  line), `widthPt`, `dash` (as on a
  textbox), `style` (`heading-rule` or `plain`), `startArrow`/`endArrow` (`none`, `arrow`, `triangle`,
  `stealth`, `diamond`, `oval`) at the `from`/`to` end. A glued end
  attaches to the element's connection site of that side (`a:stCxn`/
  `a:endCxn`, as PowerPoint glues): pptc glues to rectangles (`rect`,
  `roundRect`, `round1Rect`, `round2SameRect`, `snip1Rect`, `plus`), the
  `ellipse`, `diamond` and `triangle`, the flowchart process, alternate
  process, decision, terminator, document, predefined-process and
  connector shapes, textboxes, pictures and placeholders -- existing ones
  (a group's child too) or ones added before it in the document; a group,
  table, chart, line or another geometry fails with `E_SCHEMA`. A glued
  or `elbow`/`curved` connector is a real connector (`p:cxnSp`, `state`
  reads its `from`/`to` and `route`): a straight one runs between the
  sites, an elbow or curved one leaves each site along its side -- three
  segments (`bentConnector3`, `curvedConnector3`) when both sides lie on
  one axis (the middle one halfway, or a quarter inch beyond both ends
  when they face the same way), two (`bentConnector2`, `curvedConnector2`)
  when they lie on different axes; an elbow whose side faces away from
  the other end leaves (or enters) it by a quarter-inch stub first --
  four or five segments (`bentConnector4`, `bentConnector5`); where a
  path would cross a glued box -- also an elbow's loop beyond sides
  facing the same way, by five segments -- it runs around the boxes (a quarter inch
  beyond both, on the nearer side, or halfway in the gap between them;
  boxes closer than half an inch get less clearance, down to a sixteenth
  of an inch between them: give the boxes room or choose other sides).
  Ends aligned or nearly so (a loop between stacked boxes) take a box at
  least a point wide: the end moves by less than two points, away from
  its box or along its side; a free end lies where it is. When an
  `el.set` frame moves an element -- in the same apply or a later one --
  every connector glued to it (or to an element in a moved group, or lying
  in it) is routed anew, a connector glued in PowerPoint too (its path
  stays: straight, elbow or curved; an elbow takes as many segments as
  its sides need); the apply reports them (`result.rerouted`). A
  connector glued to a geometry pptc knows no sites of keeps its place
  (`W_CONNECTOR_UNROUTED`). A glued connector takes no `el.set` frame (it
  follows its ends: `E_SCHEMA`); an `el.rm` of an element unglues the
  connectors glued to it (they keep their place, `W_CONNECTOR_UNGLUED`),
  of an element a connector added in the same document is glued to fails
  (`E_SCHEMA`). Sides are the shape's own (a rotated shape turns its
  sites); a triangle's sites assume its default apex.

The overlap lint (`W_ELEMENT_OVERLAP`) takes the box a rotated element
covers. Its obstacles are text placeholders and the footer/slide-number/
date area, textboxes and shapes with text (as the document leaves it),
tables, charts and groups -- existing or added earlier in the document,
as the document's `el.group` and `el.ungroup` leave them; a group
counts by its elements that show text (each with its own frame, where
the document's `el.set` frames leave it: a child given a frame after its
group moved lies where that frame says, one given before moves with the
group), not its whole frame. A group's element moved by `el.set` is
checked against the texts of the other elements of its group (named by
their path, e.g. `Gruppe / Kind B`), not against its own group.
Pictures, picture placeholders, lines and connectors, prompt boxes and
textboxes or shapes without text (a plain panel -- in this apply and in
later ones) never count; a panel that `el.set` gives text (not at the
back) is checked the other way round: each element lying over it --
existing or added in the document -- covers its text. An element sent to the back in the document
(`zOrder: "back"`, by `el.add` or `el.set`) lies behind every shape: it
is not checked, and the elements after it in the same document may cover
it (text on a background panel) -- until a later move takes it out of
the back; in a later apply such a panel counts only if it carries text.
The capacity of a placeholder takes the font size its layout gives it
(the layout placeholder's own first-level size, else the master's title
or body style); one with vertical text (rotated by 90 or 270 degrees in
the layout) swaps its width and height, a `\v` line break counts as a
line, a paragraph with an explicit `size` takes lines of that size, and
a placeholder with text columns (its own, or `el.set` `columns` in the
document) holds as many columns of lines, each as wide as a column.

The guide lint (`W_OFF_GUIDE`) runs on decks whose slide masters carry
drawing guides (`p15:sldGuideLst`; `tpl inspect` reports them with the
guide-aligned `contentArea`; a deck with several masters takes the guides
of all of them, in the order of its master list). An `el.add` element, or an element `el.set`
gives a new frame (or a table whose rows or columns it changes), warns
when an edge lies outside the content area or near but not on a
content-area edge (more than 0.02" and less than 0.25" away); the message
names the edge and the position to snap it to. The guides inside the
content area divide it: columns sit around them with gutters (equal gaps,
the outer edges on the content-area edges), so they are no snap targets,
and an edge is never snapped onto the guide its opposite edge lies on (a
narrow element) -- nor are both edges of a narrow element sent to the
same line: then the edge leaving the content area, else the nearer one,
says where it goes. An element completely inside a band between two
adjacent horizontal guides above or below the content area (a source
line, a note, a kicker) may lie there; its left and right edges are
checked as usual. Exempt are elements at the back (`zOrder: "back"`: panels and images
may bleed), lines and connectors, prompt boxes, and elements placed at a
slide edge (full-bleed). A textbox counts by its box: its edge on the
guide is enough -- give it `margin: [0, t, 0, b]` when its text must start
flush with the guide. Decks without guides never warn.

**Design fields and styles.** Free elements take what makes a slide look
designed rather than drawn, written as plain DrawingML (nothing is loaded
at runtime) and in the template's theme colours wherever a colour is
given as a slot:

- `fill` (textbox, shape) and `border` (textbox, shape; a connector's
  `color`) take a gradient `{"gradient": {"stops": [{"color", "pos",
  "transparency"}], "type": "linear"|"radial", "angle"}}` in place of a
  colour -- the form of a slide background, plus a transparency per stop
  (a glass look, a line fading out, a dark overlay over a photo); a
  gradient fill takes no `transparency` beside it (`E_SCHEMA`). Text on a
  gradient without a color of its own contrasts with the stops' mean.
- `shadow` (textbox, shape, image): `"soft"` (6 pt blur, 3 pt down right,
  the theme's `dk1` at 60 % transparency) or `{blurPt, distPt, angle,
  color, transparency}` (the ones not given as soft; `angle` in degrees,
  the direction it falls).
- `glow` (textbox, shape, image): `{color, sizePt, transparency}` (default
  the theme's `accent1`, 8 pt, 60 %).
- `radius` (shape): the corner radius of `roundRect`, `round1Rect`,
  `round2SameRect` or `snip1Rect` in inches -- the same on every size of
  shape -- or `"full"` (a pill); another shape: `E_SCHEMA`.
- `gradient` on a run or paragraph: the text filled with a gradient (in
  place of `color`), in text boxes, shapes, placeholders, table cells and
  notes alike.

`style` names a design style built from these fields and the theme colours
only, so it follows every template (the fields given beside it win):

| Style | Elements | Fields |
|---|---|---|
| `card` | textbox, shape | gradient `accent1` → `accent2` at 45°, soft shadow, on a rounded shape a 0.08" radius |
| `pill` | rounded shape | gradient `accent1` → `accent2` left to right, `radius: "full"`, no shadow |
| `glass` | textbox, shape | `tx1` at 80 % → 95 % transparency top to bottom, a 0.75 pt `tx1` hairline fading out, no shadow -- on light and dark templates alike (a slide with its own dark background in a light template: give `lt1` stops) |
| `heading-rule` | line (`shape: "line"`), connector | a 2 pt gradient `accent1` → `accent2` left to right |
| `plain` | textbox, shape, connector | none (a shape without the deck's default style) |

A style that does not fit the element fails with `E_SCHEMA`. The custom
document property `pptcDesignStyle` (`meta.props`: `card`, `glass` or
`plain`) is the deck's default style: every new shape without a `style`
of its own -- not a line, not a textbox -- takes it; elements already on
the slides keep theirs. `state --level full` reads the fields back in the
form the ops take (colours as RRGGBB), a style as the fields it wrote.

### `el.set` fields

`el.set` changes an element in place -- a top-level element by `name`,
a group's child by its path (`"name": ["Gruppe", "Innen", "Kind"]`) --
and needs at least one field; each is checked against the element's type
(`E_SCHEMA` otherwise; an unknown name or path fails with
`E_ADDR_NOTFOUND` before anything is written):

| Field | Elements | Effect |
|---|---|---|
| `text` | placeholder, textbox, shape | new rich text in the first paragraph's and run's format (alignment, bullets, font, size, color, language): a paragraph or run that sets fields of its own changes only those |
| `frame` | every element (rotation: not table/chart) | `{x, y, w, h, rotation}` -- the given keys move, resize or rotate it, the others stay (`w` or `h` 0 only on a line or connector: a horizontal or vertical one -- not both, a line keeps a length: `E_SCHEMA`); a placeholder that inherits its frame gets the layout's frame written into the slide; a group keeps its children's coordinates (they scale with it); a group's child takes its frame on the slide (as `state` reports it) -- converted into its group's coordinates, the group fitted to its children again as PowerPoint does; not inside a rotated or mirrored group (`E_SCHEMA`); a table's columns and rows scale to the new size (with `addRows`/`addCols`/`removeRows`/`removeCols` in the same op: after them -- the table takes the size given, its new rows and columns scaled with it); the connectors glued to the element are routed anew; a glued connector takes none (`E_SCHEMA`) |
| `fill` | placeholder, textbox, shape | a solid fill -- keeps the element's transparency -- or a gradient `{gradient}`; the text keeps its color -- give `fontColor` with a fill the text must contrast with |
| `transparency` | placeholder, textbox, shape | transparency of the solid fill in percent (`0` opaque - `100` invisible): of the new `fill`, else of the element's own (one without a solid fill of its own needs `fill`: `E_SCHEMA`) |
| `border`, `borderPt` | placeholder, textbox, shape, picture, connector | outline color (solid or a gradient) and width in pt |
| `shadow`, `glow` | placeholder, textbox, shape, picture | as on `el.add`; `"none"` removes one (an empty effect list stays, so no theme effect shows either) |
| `radius` | shape (rounded: `roundRect`, `round1Rect`, `round2SameRect`, `snip1Rect`) | the corner radius in inches or `full`, from the shape's frame as it is then (a later frame change keeps the ratio, as in PowerPoint: give `radius` again); another shape: `E_SCHEMA` |
| `dash` | placeholder, textbox, shape, picture, connector | the outline's dash style (`solid`, `dash`, `dot`, `dashDot`, `longDash`, `longDashDot`, `longDashDotDot`, `sysDash`, `sysDot`, `sysDashDot`, `sysDashDotDot`) |
| `fontColor` | placeholder, textbox, shape | color of every run |
| `altText`, `title` | every element | alt text (`cNvPr@descr`) and title; `""` removes them |
| `hyperlink` | placeholder, textbox, shape, picture | click target of the whole element: a URL or a slide link (`slide:SEL`); `""` removes it |
| `image` | picture, filled picture placeholder | another image in place: the frame and animations stay, the image is cropped centered (or at `focus`) to fit the frame (like a picture placeholder fill; an image of unknown size stretches) -- a picture fitted with `contain` (a negative crop inset) gets the new image contained; an SVG shows through PowerPoint's SVG extension |
| `focus` | picture, filled picture placeholder | which part of the image stays visible (a keyword or `{x, y}`, as for picture placeholders): the image -- the new one with `image`, else the picture's own -- is cut anew to cover the frame; `state` reads an off-centre crop's `focus` back (from a crop that cuts one axis, as pptc cuts; a centred crop reads none) |
| `cells` | table | `[{row, col, text, fill, transparency, color, bold, align}]` -- 0-based grid position, header row 0; at least one field besides the position; the text keeps the cell's format, a `fill` replaces the cell's and its text takes `dk1`/`lt1` by contrast unless `color` is given; a cell covered by a merge fails |
| `addRows` | table | `{at?, rows}` -- rows inserted at `at` (default: appended) in the format of the neighbouring body row (the row above; at 1, below the header row 0, the first body row; the first row at 0 -- not above a header row: `E_SCHEMA`); one value per column; the frame grows (checked like a moved element; past the slide's edge: `W_OFF_SLIDE` -- an automatic row counts as at least 0.3" high, also the rows earlier applies added) |
| `removeRows` | table | `[indices]` -- rows taken out; a row of a vertical merge fails; removing row 0 of a table with a header row leaves it without one |
| `addCols` | table | `{at?, cols}` or `{at?, count}` -- columns inserted at `at` (default: appended): `cols` one array per new column with one value per row, header row first, `count` empty columns; each takes the format of its left neighbour (the first column at 0) and its width, the frame widens (checked like a moved element; past the slide's edge: `W_OFF_SLIDE`); not inside a horizontal merge |
| `removeCols` | table | `[indices]` -- columns taken out, the frame narrows by their width; a column of a horizontal merge fails, a table keeps one column |
| `style` | table, textbox, shape, connector | a table: the table style (as on `el.add`): the cells' own fills (a picture fill stays), borders, text colours and bold go, so the style shows. A textbox, shape or connector: a design style (as on `el.add`, checked against the element) -- its fields replace the element's, the fields the op gives beside it win; the text keeps its color (give `fontColor`) |
| `banding` | table | `{firstRow, lastRow, firstCol, lastCol, bandRow, bandCol}` -- the given style options change, the others stay; `firstRow: false` lets `addRows` insert at 0 |
| `data` | chart | new data in the `el.add` chart vocabulary: `{categories, series: [{name, values, type, axis}]}`, scatter/bubble `{series: [{name, x, y, size}]}` (`x` shared by every series) -- without `categories` a category chart keeps its own; `null` is an empty point; a series' `type`/`axis` moves it (combination charts); see below |
| `zOrder` | every element | stacking order: `front`/`back` to the top/bottom of the slide's shapes, `forward`/`backward` one shape up/down; the moves follow the op order, after the elements the document adds are placed; a group's child moves within its group |
| `rename` | every element | a new name (`cNvPr@name`, as PowerPoint's selection pane shows it): later ops of the document and later applies address it by the new name (a renamed element of the same document gets exactly that name, without a generated suffix); a name another element is addressed by -- on the slide, or in the element's group -- fails with `E_ADDR_AMBIGUOUS`; glue goes by shape id and stays. pptc never renames an element on its own (except its own ring helper `PptcRipple <trigger>` along with a renamed trigger) |

Chart `data` rewrites the chart in place -- one made by pptc or in
PowerPoint/Excel, a template's included: the cached categories, values,
series names and point counts of its part, the formulas (`Sheet1!$B$2:$B$5`,
the chart's own sheet) and the cells of its embedded workbook (names in the
header row, categories in the first column, one value column per series,
shared strings, the table over the data), so PowerPoint's *Edit Data*
shows the new data. Type, axes, labels, number formats, colours, legend
and extensions stay. A `null` value is an empty point (a gap, as `state`
reads it): the chart caches no point there, the workbook cell is empty --
never fill a gap with 0. Shared strings no cell uses any more go; a
series without a name whose name lives in the workbook's header row is
named `Series N` there and in the chart (the workbook's table names its
columns by the header cells). A date
axis (dates as category serial numbers) is not checked against a
PowerPoint-made chart: give its categories as `state` reads them
(numbers keep the axis' number format). A series beyond the old ones is a copy of the last
one (its format; the next colour: the next theme accent, pptc's next
default colour, else PowerPoint's automatic one), trailing series go with
their labels and trendlines; per-point formats and labels of points that
are gone go too. Data of the wrong shape fails with `E_SCHEMA`: values
per series unequal to the categories (or, without `categories`, to the
chart's), `x`/`y` on a category chart or `values` on a scatter/bubble
chart, bubbles without `size`, new `categories` on a chart with
multi-level categories (leave them out: values only), a combination of
scatter/bubble and other types. A series given `type` (`column`,
`columnStacked`, `line`, `area`, `areaStacked`) or `axis`
(`primary`/`secondary`) moves in place into the group of that type and
axis -- its index, order, name, data, labels and colour stay, the
secondary axes come with the first series on them and go with the last
(a series without them stays where it is, a new one joins the one before
it); a chart of columns, lines and areas only (a horizontal bar, pie,
scatter, ... chart: `E_SCHEMA`), at least one series on the primary axis. A workbook pptc cannot rewrite (linked
from another file, unreadable, data not in one table) stays as it is with
`W_CHART_WORKBOOK`. A chart planned earlier in the same document gets
its `data` replaced (checked as an `el.add` chart: numbers only). Read the current data
with `state --level full` (`chart`) first.

Table fields apply in the order `removeRows`, `removeCols`, `addRows`,
`addCols`, `style`, `banding`, `cells`, each seeing the result of the one
before; the table style and the cell formatting stay (but for `style`),
the frame's height follows the rows and its width the columns. A table
whose body rows are banded by their own fills (`el.add` `altRowBg`) is
banded again after rows came or went (fill and text colour; a cell's own
highlight stays); a table its style bands (`bandRow`) needs nothing. An element generated or a
picture placeholder filled earlier in the same document is changed in its
plan instead (the `el.add` vocabulary: a planned connector takes `border`/
`borderPt` as its `color`/`widthPt` but no `frame` -- its `from`/`to`
place it -- and no `hyperlink`, a planned image no `border`/`borderPt`, a
planned textbox `fontColor` on its runs). Ops of one document that meet
on an element compose in op order: `el.rm` drops the edits and stacking
moves planned for the element; a later `slide.fill` text replaces an
earlier `el.set` text of the placeholder (an `append` to it fails with
`E_SCHEMA` -- give the whole text once), and `title:` selectors follow;
an `el.set` on a footer, slide-number or date placeholder (a stacking
move included) holds although a `slide.fill` sets that field anew in the
document (either order; its text gives way to the layout's copy, but for
`true` on a layout without one, where the slide keeps its own as it is),
an `el.rm` after it removes the layout's copy, and
one removed by `false` is gone (`E_ADDR_NOTFOUND` for a later `el.set`). Every `el.add` element also takes `altText` and `title`; a picture
is never described by its file path. Replacing an image keeps the old alt
text: give `altText` together with `image`. Replacing an image destroys the old
one in the deck -- the skill does it only on the user's explicit request.

### `text.replace`

`{ "op": "text.replace", "find": "2025", "replace": "2026", "slide": SEL,
"matchCase": false, "wholeWord": false, "notes": false }` replaces plain
text -- a case-insensitive substring match by default (`matchCase`,
`wholeWord` narrow it), within one paragraph (a line break in `find` or
`replace` fails with `E_SCHEMA`) -- in every shape, placeholder and table cell of the deck -- or of
`slide` only --, in the node texts of its SmartArt graphics, in the
speaker notes with `notes: true`, never in fields (slide number, date)
and never in charts: a targeted slide whose chart (its titles, series
names and categories -- not its numbers) holds the text raises
`W_REPLACE_SKIPPED` (series names and categories change with `el.set`
`data`). In a SmartArt graphic the replacement changes the node text in
its data part (`dgm:dataModel`) and the shapes of its drawing cache
(`dsp:drawing`, PowerPoint's laid-out copy) alike, so PowerPoint shows
the new text without laying the graphic out anew; its layout, shapes and
nodes stay, and the count includes it. `state` lists a SmartArt graphic
(type `other`) with `smartArt: { layout, nodes: [{ text, level }] }`
(the layout by the last segment of its id, the nodes depth first; also
on the text level). The content guard lets only the runs of the
SmartArt parts change and checks that every drawing shape that showed
its node's text still does. A match
may span runs (text split by formatting):
the first touched run takes the replacement and keeps its format. The op
sees the deck after every earlier op of the document (text set or
elements added before it are replaced, later ones are not), and slide
`title:` selectors after it see the new titles. Zero matches is no error.
The apply result reports every `text.replace` in `result.replacements`
(not under `--dry-run`, which gives no preview of the counts): `{ "op": 2, "count": 5, "slides": [ { "id": 257,
"index": 1, "count": 5 } ] }` -- `op` is its position in the document,
the counts are per output slide (a copy made after the op counts its own).

### Sections

PowerPoint sections group consecutive slides. The fill field `section:
"Name"` on `slide.add`/`slide.fill` starts a section at that slide
(created if missing): it runs up to the next section start, so a slide
inside a section splits it (a section left without slides goes; a slide
already in a section of that name stays). In a deck without sections the
slides before the first one form `"Default Section"` -- as PowerPoint
does; rename it with `section.rename`. `{ "op": "section.rename", "from":
"Teil 2", "to": "Ergebnis" }` renames a section, `{ "op": "section.rm",
"name": "Teil 2" }` removes one: its slides stay and join the previous
section (the next one when it was the first; removing the last section
leaves the deck without sections). Names are unique: a name in use fails
with `E_SCHEMA`, an unknown one with `E_ADDR_NOTFOUND`. Added, copied and
moved slides join the section of the slide before them (the first section
when they lead the deck). The ops compose in document order; `state`
reports each slide's `section` (levels `text` and `full`) and the section
names in deck order (`sections`).

### Groups

`{ "op": "el.group", "slide": "id:257", "els": [ "Box", "Kreis" ],
"name": "Paar" }` groups elements of one level -- the slide's top-level
elements, or the children of one group (`["Gruppe", "Kind A"]`) -- under
a new name: existing elements and elements added earlier in the document,
shapes, textboxes, pictures, connectors, groups and charts (PowerPoint
groups no placeholder, table, SmartArt or media: `E_SCHEMA`). The group
lies where the frontmost element lay, its members in their stacking
order; its child space is its box (the bounds of the members' turned
boxes), so every member keeps its transform and nothing moves on the
slide. `{ "op": "el.ungroup", "slide": "id:257", "el": "Paar" }` puts a
group's children in its place, one level up, and bakes the group's
offset, scale, flips and rotation into each child's own transform (a
child group keeps its child space, so what lies in it follows) -- again
nothing moves (`state` reads the same frames and rotations); a child
turned in a group scaled unequally keeps its box scaled (PowerPoint's
ungroup does the same). Ids stay, so connectors stay glued and effects
stay on their elements; an animated group (an effect on the group, or an
interactive sequence it starts) is not ungrouped (`E_SCHEMA`: clear its
animations first, `anim.clear` with `target` or `on: {click}`), nor is a
rotated or mirrored group holding a table or chart. The regrouped
elements change their addresses at once, for the later ops of the same
document too, as `state` lists them after the apply (`children` with
their `path`): the new group by its name, its members by their path in
it (`["Paar", "Box"]`; at the top level they are gone), an ungrouped
group's children at its level -- `el.set`, `el.rm`, `anim.*` and
`anim.explain` targets and triggers, connector ends, `slide.morph`
changes and a layout change of the slide take them. A group the document
formed and then removes goes as its members (the same slide comes out),
one it formed can be ungrouped again (unless animated) or renamed; an
element removed from a group leaves it. The frame of an element the
document added into a group cannot be set after an op of the document
set the group's frame (`E_SCHEMA`: set it before, or move the group).
The content guard checks, as the document leaves the regroups, that the
members lie in their group (under its last name; members that left by a
later op aside), that an ungrouped group is gone and everything in it
that no op removed stays, that no other group is dissolved and no group
comes that no op forms, and lets exactly the connectors in an
ungrouped group change their geometry.

### Review comments

`{ "op": "comment.add", "slide": "id:257", "author": "Erika Muster",
"initials": "EM", "text": "Check the numbers.\nSecond line" }` adds a
modern (threaded) comment as PowerPoint 365 writes it: the deck's authors
part (`ppt/authors.xml`; an author once by name, a fresh GUID), the
slide's comment part (related from the slide, named in its extension
list), a GUID and the creation time per comment, the slide moniker (its
sldId and creation id -- a slide without one gets one; a `slide.copy` or
`slide.morph` copy gets a creation id of its own, its comments name the
copy and get GUIDs of their own). `"replyTo": 0`
makes it a reply to the slide's comment of that 0-based index, as `state`
lists them (the comments added earlier in the document count on; a
missing one fails with `E_ADDR_NOTFOUND`). The `author` is required --
pptc never invents one; `initials` default to the first letters of the
name. A slide with classic comments (PowerPoint 2019 and earlier) takes
none (`E_SCHEMA`; PowerPoint converts them when it saves the deck).
`state` lists a slide's `comments` on the text and full level (`author`,
`initials`, `text`, `created`, `replies`, `resolved: true`, `legacy:
true` for a classic comment) and counts them on the summary level. A
copied slide keeps its comments, which then name the copy, with GUIDs of
their own (a reply's link to its comment along). The content guard lets
exactly the planned comments and replies come and every other comment
keep its XML (a copy's by their places); `verify` checks that every
comment names an author of the authors part, its id once in the deck,
and that the slide's extension list names its comment part. An apply
repairs a comment or reply whose GUID an earlier slide's comment
carries (as pptc 1.2's slide copies left them): it gets a fresh GUID, a
reply's link to its comment along; such a copy gets a creation id of
its own when it carries its source's, and the slide monikers of its
comments name it (`W_REPAIRED`; the guard compares that slide's
comments by their places: exactly the renewed GUIDs may change, every
other comment and reply keeps its id).

### Animations

Native PowerPoint animations -- entrance, emphasis, exit and motion
paths --, as the Animation Pane lists them: one flat list of effects per
sequence, in the order they play.

```json
{ "op": "anim.set", "slide": "id:257", "mode": "append", "steps": [
  { "target": "Title", "type": "entrance", "effect": "fade" },
  { "target": { "el": "Body", "paragraph": "each" }, "type": "entrance",
    "effect": "fly", "dir": "left", "start": "after" },
  { "target": { "el": "Chart", "series": 1 }, "type": "entrance",
    "effect": "wipe", "dir": "bottom" },
  { "target": ["Diagram", "Step 2"], "type": "emphasis", "effect": "growShrink",
    "amount": 120, "start": "with", "delay": 0.5 } ] }
```

- **`anim.add`** appends ONE effect (the step's fields beside `op`,
  `slide` and `on`), **`anim.set`** a list (`steps`) -- `mode`
  (required): `"append"` adds them, `"replace"` takes the place of every
  effect of the sequence --, **`anim.clear`** removes effects: all of the slide, those
  of one sequence (`on`), those of one element (`target`), or both.
- **Sequences.** `on` is `"main"` (default) or `{ "click": "Button" }`:
  the interactive sequence a click on that element starts (a trigger).
- **A step**: `target` (an element's name or a group child's path; a
  part: `{ "el", "paragraph": n | [first, last] | "each" }` -- `each`
  one effect per paragraph with text, the first at the step's start, the
  others on click --, `{ "el", "series": n }` or `{ "el", "category": n }`
  of a chart), `type` (`entrance`, `emphasis`, `exit`, `path`), `effect`
  and `dir` (the catalogue: `pptc help anim`; `dir` is the side an
  effect comes from or goes to -- `top`, `right`, `bottom`, `left`,
  corners --, `in`/`out`, `horizontal`/`vertical`, ...; default:
  PowerPoint's), `start` (`click` -- default --, `with` the previous,
  `after` it), `duration` and `delay` in seconds, `repeat` (a count or
  `"indefinite"`), `rewind`, `autoReverse`, `color` (the target colour of
  `changeFillColor`, `changeLineColor`, `changeFontColor`), `amount`
  (`growShrink` size in percent, `spin` degrees, `transparency` percent
  -- 0 makes a transparent element opaque again), `path` (a motion path
  of its own in PowerPoint's syntax, relative to the slide size:
  `"M 0 0 L 0.25 0 E"`) and `ease` (a motion path's speed: `smooth` --
  PowerPoint's smooth start and end, half the time each, the
  catalogue's own and the default -- or `linear`; `state` reads
  `linear` back).
- **The effects are PowerPoint's own.** The catalogue -- 281 effect x
  option templates: 51 entrance, 30 emphasis, 51 exit and 64 motion-path
  effects -- was generated by PowerPoint itself (a maintainer script,
  `scripts/dev/anim-gen.mjs`, never at runtime) and is bundled; pptc
  fills in the target, the times and the parameters. Every generated
  timing read back and written by pptc equals PowerPoint's byte for
  byte.
- **Plan-time checks.** An unknown effect, option or parameter fails
  with `E_SCHEMA` naming the valid values; an unknown target or trigger
  with `E_ADDR_NOTFOUND`; a paragraph or series an element does not have
  with `E_SCHEMA`.
- **Existing timelines** are append-only: every effect another program
  (or an earlier apply) wrote keeps its XML byte for byte, pptc's
  effects follow it (`with`/`after` join its last click). Effects go only
  as an op says -- `replace`, `anim.clear`, or with their element:
  `el.rm` removes the element's effects and the sequence it triggers;
  an `el.set` text, `slide.fill` text or `el.set` data that leaves an
  element fewer paragraphs, series or categories removes its effects on
  the lost ones (with their build entry when none is left,
  `W_ANIM_DROPPED`; a `text.replace` never changes the paragraphs). A
  `slide.copy` keeps the animations; an `el.set rename` keeps them on
  the element (later ops address the new name).
- **Read back.** `state --level full` lists a slide's `animations` as
  `{ main: [steps], triggers: [{ click, steps }] }` -- the form
  `anim.set` takes (fields at their default left out); an effect the
  catalogue does not know reads `"effect": "unknown"` with its `preset`.
- **The end picture stays complete.** An exit effect on an element lying
  over text warns (`W_ANIM_STATIC`): the static picture shows the
  element, not the text. Animate with restraint: one idea per click, the
  slide readable without animation.
- **Guard.** The content guard compares the animations of every touched
  slide: an effect of the input keeps its XML, sequence and order unless
  its element left or an op removed it, and a slide no animation op
  touches gains none; verify checks that every time node id is unique,
  every build entry has its effect and every effect on a paragraph,
  series or category names one its shape has (an input deck with such
  a stale effect stays editable: `W_INPUT_DEFECT`).

### Explainer animations

`anim.explain` builds an explainer animation from plain steps over
named elements -- the layout stays with the caller (`el.add`, the
content area and guides); the op only says what happens per click.

```json
{ "op": "anim.explain", "slide": "id:257", "mode": "replace", "steps": [
  { "show": [ "Client", { "el": "Notes", "paragraph": 0 } ],
    "say": "The client sends a request." },
  { "send": { "el": "Req1", "along": "Hop1" }, "highlight": { "el": "Server" },
    "dim": [ "Standby" ] },
  { "send": { "el": "Ok", "along": "Hop1", "reverse": true, "arrive": "pulse" },
    "undim": [ "Standby" ], "wait": 1 },
  { "show": [ { "el": "Load", "effect": "wipe", "dir": "left" },
    { "el": "Notes", "paragraph": 1 } ] } ] }
```

- **One step, one click.** A step's effects play at once: its first
  effect starts on a click (with `wait: s`: `s` seconds after the
  previous step ends, no click -- PowerPoint's "After Previous" with a
  delay), the others with it. `on` takes the sequence a click on an
  element starts (`{ "click": "Button" }`), as for `anim.set`.
- **`show` / `hide`**: elements (a name, a group child's path) or
  paragraphs of a text (`{ "el", "paragraph": n | [first, last] }`) enter
  or leave -- `fade`, 0.5 s by default; an item `{ "el", "paragraph"?,
  "effect"?, "dir"?, "duration"? }` takes an effect of its own (a load
  bar wiping in: `"effect": "wipe", "dir": "left"`; an option or a
  duration alone applies to the default effect), checked against the
  catalogue as `defaults` are. An element (or paragraph) whose first
  show or hide is a show starts hidden; every other element stays as it
  is.
- **`highlight`** (one or a list): `{ "el", "style": "color" }` (default) gives the
  element's fill a colour (`color`, default `accent2`) until the next
  step brings its own fill back (two `changeFillColor` effects; the
  element needs a solid fill; the way back writes the fill as the slide
  gives it -- a theme colour stays the theme slot, with its lighter or
  darker variant; `state` reads such a variant's way back without a
  `color`, as pptc's colours carry no modifiers), `"style": "pulse"` pulses it once
  (`flashBulb`, PowerPoint's Pulse).
- **`dim` / `undim`**: names made transparent (the `transparency`
  emphasis, 60 % by default: `defaults.dim.amount`) until an `undim`
  makes them opaque again (`transparency` 0 %) -- for the elements a
  step does not concern (the servers the load balancer did not pick).
  The static picture shows them opaque. A dim of a dimmed or hidden
  element, an undim of one not dimmed, both in one step fail with
  `E_SCHEMA`.
- **`move`** (one or a list): `{ "el", "to": { "dx", "dy" } }` (inches) or
  `{ "el", "to": { "x", "y" } }` (its top-left corner; an axis left out
  stays) -- from where its earlier moves left it -- or
  `{ "el", "along": "Connector", "reverse"? }`: along a straight, elbow
  or curved connector from its start (from its end with `reverse`; a
  curve as pptc routes it -- `curvedConnector2`/`3` -- is written as
  cubic `C` segments of the motion path; a curve PowerPoint drew another
  way fails with `E_SCHEMA`). `ease`: `smooth` (default:
  `defaults.move.ease`) or `linear`. The first move
  of an element along a connector puts its centre on the connector's
  start (its frame changes: the static picture shows it there) -- unless
  a motion path of another sequence of the slide (or of the sequence an
  `append` continues) moves it already: then it crosses from its place
  to the connector's start and the frame stays, so those paths -- each
  relative to the frame -- keep playing from the right place; a later
  one first crosses to the connector's start. The
  path follows the connector as it lies when the op applies -- place and
  route first, explain last; after moving a packet, a box or a
  connector of a hop in a later apply, run the explainer again (`mode:
  "replace"`: the paths an earlier apply drew do not follow); `el.rm`
  of a connector a planned move follows fails. A move is a motion path (`lineRight` with its own path).
- **`send`** (one or a list): `{ "el", "along": "Connector", "reverse"?,
  "arrive"?: "ripple" | "pulse" | "none", "ease"? }` carries a packet
  -- a pill with its text, a dot and its label grouped, any top-level
  shape, textbox, picture or group -- along a connector. Its frame never
  changes: in the static picture (print, PDF, normal view) it is a label
  of its hop, where the author put it (beside the connector). In the
  step it zooms in at the connector's start (`defaults.send.show`,
  0.25 s), travels along it (`defaults.move.duration`; its motion path
  starts at the connector's start relative to its place), zooms out at
  the end (`defaults.send.hide`, 0.25 s, delayed by the travel time),
  and the arrival plays there: `ripple` (default) a ring at the centre
  of the element the connector's end (with `reverse`: its start) is
  glued to -- at the end point when it is glued to nothing --, `pulse`
  that element pulses (`flashBulb`; an end glued to nothing fails with
  `E_SCHEMA`), `none` nothing. The highlights of a step with a send
  play on arrival; the colour reset of the previous step's highlights
  at the step's start. A packet starts hidden (its first effect is the
  send's entrance) and is hidden after each send; it may be sent again.
  An element that is sent is only ever sent -- a show, hide, move,
  highlight or dim of it in the same explainer, an appended send of an
  element the sequence appended to animates otherwise (its first
  entrance would hide it from the slide's start), an appended other
  action on a packet that sequence sends, a packet sent twice in one
  step, two rings in one step fail with `E_SCHEMA`. A waited step after a
  send step starts when the whole step ends (the ring included).
  `el.rm` of a connector a planned send follows fails (`E_SCHEMA`, as
  for a move); `el.rm` of the element a ring arrives at lets the ring
  play at the connector's end point. A send's arrival belongs to it:
  `el.rm` of the packet (or of a group holding it) takes its rings
  along, and a ring helper left without rings goes too (as with a
  `replace` explainer without rings). The rings an earlier apply wrote
  go too: read back, a ring belongs to the send it directly follows in
  its click group (the packet's entrance, path and exit, then the
  helper's appearance, jump, growth and fade -- as pptc writes them),
  and exactly those effects of the helper go (the content guard lets
  them go by their positions among the helper's effects). A `pulse`
  arrival goes with its packet in the same document; one an earlier
  apply wrote stays (read back it is a highlight pulse of that step:
  the box still pulses -- run the explainer again with `replace` to
  drop it).
- **The ring helper.** PowerPoint cannot draw a ring out of nothing, so
  pptc adds ONE helper element per sequence that needs it: a circle of
  0.3 in, no fill, a 3 pt line in the full `defaults.send.ripple.color`
  (default `accent2`; given again, it recolours the helper), named
  `PptcRipple` (a trigger's sequence: `PptcRipple <trigger>`), placed off
  the slide, right of it -- the static picture, print and PDF never show
  it, and no lint flags it. Each ring: the helper jumps to the arrival
  (a motion path of 0.01 s), appears, grows to 400 % (put back to its
  size when done) in 0.6 s, fading out from 40 % of the grow on (0.36 s)
  -- a clear pulse ring; the next ring of the sequence
  reuses it. A re-run reuses it (and brings it to the front again), an `anim.explain` `replace` without
  rings removes it, `slide.copy` keeps it, the copy `slide.morph` makes
  drops it (and Morph's pairing leaves it out), `el.rm PptcRipple`
  removes it with its effects. A helper left without rings goes: after
  `anim.clear` or `anim.set` `replace` of its rings, after `el.rm` of
  its trigger (also in a later apply) or of the packets whose rings it
  plays. A trigger renamed since keeps one helper: the next explainer on
  its new name renames `PptcRipple <old>` to `PptcRipple <new>`; an
  explainer on another element now named `<old>` neither reuses nor
  removes it -- the renamed trigger's helper takes its new name, the new
  trigger gets a helper of its own. pptc knows a helper by its name and
  its make -- a shape without text and fill, wholly off the slide --: an
  element of the user's under such a name (on the slide, with text or a
  fill) is never taken for one, reused or removed as idle; a send of
  that sequence then fails with `E_SCHEMA` (rename it). `state` lists it
  like any element.
- **`say`**: one paragraph of the speaker notes per step, `[n] text` for
  step n (`[Button n] text` in the sequence a click on `Button` starts).
  `mode: "replace"` takes the place of every effect of the sequence and
  of the paragraphs a former `anim.explain` of the sequence wrote (the
  new ones where the first old one stood; every other paragraph stays);
  `"append"` adds effects after the existing ones and numbers its
  paragraphs on -- its steps start from what the sequence leaves visible
  (an element it hid needs a `show` again before a step moves,
  highlights or hides it: `E_SCHEMA` otherwise) and from where its
  motion paths left the elements it moved: an element's first move
  starts at the end of its last motion path in the sequence (as read,
  or planned earlier in the document; a path played back with `rewind`
  leaves it where it was), an `along` then crosses to the connector's
  start and the element's frame stays, so the existing paths play on
  from the right place. pptc follows paths of absolute lines and curves
  (`M`, `L`, `C`, `E`, as its own moves -- along curved connectors too
  -- and PowerPoint's line and curve paths write them: a curve ends at
  its last point); an appended move of an element the sequence moved on
  a relative or closed path fails with `E_SCHEMA`. `anim.clear` and `anim.set` `replace` remove
  effects only: the `[n]` paragraphs stay (a later `append` numbers on
  from them) -- `anim.explain` `replace` and `slide.morph` manage them,
  `slide.fill` `notes` sets the notes without them. `mode` is required.
- **`defaults`**: `show` / `hide` `{ effect, dir, duration }` (an
  entrance / exit effect of the catalogue), `highlight` `{ color,
  duration }`, `move` `{ duration, ease }` (default 1 s, `smooth`; a
  send travels as long), `dim` `{ amount }` (default 60; PowerPoint's
  transparency changes at once: no duration), `send` `{ show, hide,
  ripple: { color } }` (the packet's entrance and exit effects, default
  `zoom` `in` and `out`, 0.25 s; the ring's colour).
- **Smooth motion.** Every motion path an explainer writes eases in and
  out (PowerPoint's smooth start and smooth end, half the time each --
  `accel`/`decel` 50 %, as PowerPoint writes its line paths); `ease:
  "linear"` per move or send (or `defaults.move.ease`) moves at one
  speed.
- **Plan-time checks.** Unknown names fail with `E_ADDR_NOTFOUND`; a
  show of a visible element, a hide of a hidden one, a highlight, move
  or dim of a hidden one, an element shown whole and by paragraph, a
  colour highlight without a fill, a move or send along no connector,
  an appended move of an element the sequence moved on a relative path,
  the send checks above, a step that animates nothing fail with
  `E_SCHEMA`. `W_ANIM_STATIC`
  warns when a hidden element (a packet too: its place) covers text or a move (by offsets or to
  places) ends over text and the element stays (its last effect in the
  sequence that moves it no exit -- another sequence's exit, a button's
  that may never be clicked, does not count); where moves along a
  connector end the apply checks (the engine
  routes the connector: not under `--dry-run`). Text counts by the box
  it takes in its frame (estimated from its lines, largest font size,
  anchoring, paragraph alignment -- left where a paragraph inherits
  one -- and margins; a placeholder's whole frame; a group's text by
  the boxes of its elements' texts), so a token on a box's edge beside
  its label does not warn, also when the boxes are grouped.
- **Read back.** `state --level full` reads the expansion as the normal
  flat list of `anim.set` steps (the ring helper's effects too); `el.rm`,
  `slide.copy` and `slide.morph` treat its effects as any others -- the
  copy `slide.morph` makes drops them with its `[n]` notes paragraphs
  (the other paragraphs stay) and its ring helpers.
- **Guard.** The content guard expects the ring helper the plan adds
  (exactly one top-level shape of its name) or removes (none); removing
  it keeps the slide's assets checked (it carries no content).

### Transitions and Morph

How a slide enters in the slide show: a `transition` field on `slide.add`
and `slide.fill`, and the sugar op `slide.morph` for PowerPoint's Morph.

```json
{ "op": "slide.fill", "slide": "id:257", "transition": { "type": "fade" } }
{ "op": "slide.fill", "slide": "id:258", "transition": { "type": "push", "dir": "left",
  "duration": 0.8, "advance": { "click": true, "after": 5 } } }
{ "op": "slide.fill", "slide": "id:259", "transition": "none" }
{ "op": "slide.morph", "from": "id:257", "ref": "next", "changes": [
  { "op": "el.set", "name": "Box", "frame": { "x": 8, "y": 4 }, "fill": "accent2" },
  { "op": "el.rm", "name": "Hint" },
  { "op": "el.add", "elements": [ { "type": "shape", "shape": "ellipse", "name": "Dot",
    "frame": { "x": 1, "y": 5, "w": 1, "h": 1 } } ] } ] }
```

- **`transition`** `{type, dir?, by?, duration?, advance?: {click?,
  after?}}` sets the slide's transition in place of the one it has;
  `"none"` removes it (`{type: "none", advance: {after: 5}}` keeps no
  effect but advances after 5 s). `type` and `dir` come from the
  catalogue (`pptc help transitions`): PowerPoint's menu names (`fade`,
  `push`, `wipe`, `split`, `cover`, `shape`, `vortex`, ...) and their
  Effect Options -- for a moving transition the side the new slide comes
  from (`push` `dir: "left"` = *From Left*); `by` (`object`, `word`,
  `char`) only for `morph`. Without `duration` a transition takes the
  duration of PowerPoint's menu; `advance` defaults to on click, `after`
  (seconds) advances automatically. An unknown type or option fails with
  `E_SCHEMA` naming the valid ones. A sound the old transition plays
  stays (pptc sets none).
- **Catalogue.** 149 transition x option templates, PowerPoint's own XML:
  generated at development time by PowerPoint itself
  (`scripts/dev/trans-gen.mjs`, never at runtime) and bundled; the
  writer reproduces every transition PowerPoint wrote byte for byte (the
  oracle test) -- `p:transition` with PowerPoint's speeds (`spd`) and,
  where the effect or a duration needs a newer reader, the
  `mc:AlternateContent` with a fallback for older ones.
- **Foreign transitions** stay byte for byte unless a `transition` field
  or `slide.morph` addresses the slide; a copy keeps its source's.
- **Morph.** `{type: "morph", by}` or **`slide.morph`** `{from, ref?,
  changes, by?, duration?, advance?}`: the copy of `from` goes right
  after it, its animations dropped (the copy of a hidden slide stays
  hidden, as `slide.copy` keeps it: `W_MORPH_HIDDEN`); `changes` -- `el.add`, `el.set`,
  `el.rm` payloads without `slide`, addressed as everywhere (group paths
  included) -- apply to the copy in order; `ref` names it for later ops.
  PowerPoint morphs the elements the two slides share from the old
  state into the new: what moves, resizes, recolours or changes its text.
- **Pairing.** Microsoft documents (*Morph transition: Tips and tricks*)
  that two elements of the same type whose names start with `!!` and are
  equal always morph, that a `!!` element never pairs with one without
  `!!`, and that charts cross-fade. Beyond that PowerPoint's matching is
  undocumented; the report labels pptc's view of it: the same full name
  and type (a duplicated slide keeps its names -- `slide.morph` and
  `slide.copy` keep the names of elements planned on the source) -- a
  shape only with the same text: one whose text changes fades out and in
  (PowerPoint's slide show, seen in the video check; with `by` `word` or
  `char` its matching words still move), unless both carry one `!!name`
  --, else the same type and the same text or picture. `result.morph` (also on
  `--dry-run`) lists per Morph slide the pairs (`match`: `!!`, `name`,
  `content`), `fadeOut` and `fadeIn`. pptc never renames on its own:
  `el.set rename` gives two elements a `!!name` (an `el.add` name with
  `!!` is written as given, without the generated suffix).
  `W_MORPH_UNMATCHED` flags an element meant to morph without a partner.
- **Read back.** `state` reads a slide's `transition` in the same form
  (fields at their default left out, `sound: true` when it plays one; a
  transition the catalogue does not know reads `type: "unknown"` with
  its `effect` element; `sound` and `effect` are read only -- leave them
  out when passing the form back).
- **Guard and verify.** The content guard fails a transition that
  changes on a slide no op set it on; verify checks that a slide has at
  most one transition, in schema order, that an `mc:AlternateContent`
  holding it has one in each branch and declares the prefixes its choice
  requires, and that a slide's `mc:Ignorable` prefixes are declared.

### Layout change

`{ "op": "slide.fill", "slide": "id:257", "layout": "TWO_COLUMN" }`
changes the layout of an existing slide, as PowerPoint's Home > Layout
does (`layout`: index or exact name, as on `slide.add`; an unknown one
fails with `E_ADDR_NOTFOUND`). The slide's placeholders are matched to
the new layout's by type and idx -- title to title, the footer band by
type, text between body, subtitle and content placeholders, a picture
into a picture or content placeholder, a table or chart into its own
kind or a content placeholder; same idx first, then in idx order:

- a **matched** placeholder keeps its content (text, picture, table,
  chart) and takes the new layout's frame -- one with a frame of its own
  (moved or resized by hand) keeps it, a table keeps its size; a picture
  that takes a new frame is cropped anew the way it was fitted (crop,
  contain or stretch);
- an **unmatched** placeholder with content stays on the slide where it
  was (its frame written from the old layout, a fresh idx when the new
  layout uses its own) -- `W_ELEMENT_OVERLAP` names a new placeholder it
  covers; an empty one goes;
- the new layout's placeholders the slide lacks come **empty** (named
  `PptcPh-<idx>`, inheriting their frame, PowerPoint shows their prompt) -- fill them in the same
  op or in any later apply; the footer band is not created (`slideNumber`,
  `date`, `footer` keep their rules);
- other elements stay as they are; a connector glued to a placeholder
  the new layout moves is routed anew (`rerouted`).

The op's `placeholders` and every later op of the document address the
NEW layout; text that no longer fits its new frame warns
(`W_TEXT_OVERFLOW`). A placeholder whose slot holds a picture, table or
chart (one the change moved into a content placeholder) takes no text
(`E_SCHEMA`) -- check `state` after a layout change. pptc's own placeholder names follow the idx
(`PptcPh-<idx>`, when free); `state` reports the new layout. The slide's
other parts (notes, images, charts) and every other slide stay as they
are. A slide added in the same document takes its layout from its
`slide.add` (`E_SCHEMA` here). Change a layout only when the user asks
for it -- never to fix an overflow or an overlap.

### Ops document semantics

- The **whole document is validated and planned first** (schema, every
  selector resolved, capacity lint); mutations run only when everything
  resolved. On failure the envelope carries `failedAt` and the deck is
  byte-identical to before.
- `expectRev` (or `--rev`) enforces the read-before-write protocol: exit 6 on
  mismatch.
- Text capacity is linted against the template geometry; warnings appear in
  the envelope, `--strict` turns them into exit 7.

## Envelope & Exit Codes

Exactly one JSON document on stdout; logs (if any) on stderr.

```json
{ "ok": true,  "cmd": "apply", "file": "...", "rev": { "before": "...", "after": "..." },
  "result": { "applied": 6, "slideCount": 12, "dryRun": false,
              "slides": { "intro": { "id": 263, "index": 0 } },
              "replacements": [ { "op": 5, "count": 2, "slides": [ { "id": 263, "index": 0, "count": 2 } ] } ] },
  "warnings": [ { "code": "W_TEXT_OVERFLOW", "slide": { "id": 263, "index": 0, "title": "Agenda" },
                  "placeholder": 13, "estimatedLines": 14, "maxLines": 12,
                  "message": "text needs ~14 lines but placeholder 13 fits ~12" } ] }
```

```json
{ "ok": false, "cmd": "apply",
  "error": { "code": "E_ADDR_NOTFOUND", "message": "op 0 (slide.fill): no slide with id 999",
             "details": { "failedAt": 0, "op": "slide.fill", "details": { "available": [ ... ] } } } }
```

`result.slides` maps the document's `ref`s to the slides they name;
`slideCount` is the deck's after the apply; `new` adds `created: true`.
A failure of the document's validation carries the Zod issues
(`details.issues`), a failure of an op its index (`details.failedAt`).

| Exit | Class | Codes |
|---|---|---|
| 0 | success (possibly with warnings) | |
| 2 | input | `E_USAGE`, `E_SCHEMA`, `E_JSON` |
| 3 | addressing | `E_ADDR_NOTFOUND`, `E_ADDR_AMBIGUOUS` |
| 4 | file/template I/O | `E_FILE`, `E_TEMPLATE` |
| 5 | engine | `E_ENGINE` |
| 6 | revision conflict | `E_REV_CONFLICT` |
| 7 | lint under `--strict`, `tpl validate` failure | `E_LINT` |
| 8 | integrity (self-verify, content or byte guard / `verify --strict`) | `E_INTEGRITY` |

| Error | Meaning |
|---|---|
| `E_USAGE` | unknown command, missing argument or option |
| `E_SCHEMA` | the ops document or a payload failed validation -- at the schema or at plan time (a field an element does not take, an unknown effect, ...) |
| `E_JSON` | the payload is not parseable JSON |
| `E_ADDR_NOTFOUND` | a slide, layout, placeholder, element, section, comment or trigger does not exist (candidates in `details`) |
| `E_ADDR_AMBIGUOUS` | a selector or key matches more than one target, or a new name is taken |
| `E_FILE` | a file or directory is missing or unreadable, or `new` would overwrite one without `--force` |
| `E_TEMPLATE` | a template is missing or malformed, or its layouts differ from the deck's |
| `E_ENGINE` | an unexpected failure inside the OOXML engine |
| `E_REV_CONFLICT` | `--rev` / `expectRev` does not match the deck (re-read with `state`) |
| `E_LINT` | lint warnings under `--strict`, or a `fail`-grade `tpl validate` issue |
| `E_INTEGRITY` | the output would carry a new repair trigger, or a slide's content would change, vanish or move although no op asked for it; `verify --strict` with findings |

Warnings never stop a write by themselves. Every warning carries `code`,
`slide` (`id`, `index`, `title`) and `message`, plus fields of its own.
`--strict` turns the first eleven into `E_LINT` (exit 7) before anything
is written; the last four are found during the write and are reported
only (details: `--strict` under [Write decks](#write-decks)):

| Warning | `--strict` | Meaning |
|---|---|---|
| `W_TEXT_OVERFLOW` | exit 7 | planned text exceeds the placeholder's capacity -- shorten or split it |
| `W_ELEMENT_OVERLAP` | exit 7 | an added or moved element covers a text-bearing shape (see the overlap lint) |
| `W_FONT_TOO_SMALL` | exit 7 | an explicit font size is below `--min-font-pt` |
| `W_OFF_GUIDE` | exit 7 | on a template with guides, an edge lies outside the content area or near but not on its edge (see the guide lint) |
| `W_OFF_SLIDE` | exit 7 | rows or columns `el.set` adds push a table past the slide's edge |
| `W_CONNECTOR_UNGLUED` | exit 7 | `el.rm` removed an element connectors are glued to: they keep their place, unglued |
| `W_CONNECTOR_UNROUTED` | exit 7 | an end of a glued connector moved, but pptc knows no connection sites of its geometry: it keeps its place |
| `W_ANIM_STATIC` | exit 7 | an element an exit hides (an `anim.explain` packet too: its place), or an `anim.explain` move ends, over text: the static picture is incomplete |
| `W_ANIM_DROPPED` | exit 7 | a text or chart change left an element fewer paragraphs, series or categories than its effects animate: those effects went |
| `W_MORPH_HIDDEN` | exit 7 | a slide given a Morph transition is hidden: its Morph never plays |
| `W_MORPH_UNMATCHED` | exit 7 | an element meant to morph has no partner on the slide before: it fades instead |
| `W_REPAIRED` | reported | the input deck carried repair triggers pptc repaired (named in the message) |
| `W_INPUT_DEFECT` | reported | the input deck carries repair triggers pptc cannot repair; they stay as they were |
| `W_REPLACE_SKIPPED` | reported | `text.replace` found its text in a chart (or unshown SmartArt data) it leaves as it is |
| `W_CHART_WORKBOOK` | reported | `el.set` `data` changed a chart whose embedded workbook pptc cannot rewrite |

## Architecture in a Nutshell

The codebase is layered strictly downward (`cli → commands → core → engine →
infra`, see [ARCHITECTURE.md](ARCHITECTURE.md)). Inside the engine, the actual
PPTX work is split across **three parts**:

1.  **The in-place engine** (`engine/inplace/`) -- edits the deck package
    directly: slides the plan does not touch are never re-imported, renamed
    or re-serialized (their parts keep every byte), new slides are created
    from the deck's own layouts, copies get their own notes, charts,
    embeddings, SmartArt, tags and comments, and every fresh part name and
    id continues above everything in use.
2.  **[PptxGenJS](https://github.com/gitbrent/PptxGenJS)** -- element
    generation only: tables, charts, textboxes, shapes and images created
    via `el.add` are rendered by PptxGenJS and transplanted into their slide
    together with their parts.
3.  **The package-wide steps** (`engine/post.ts`) -- garbage collection,
    sections, content types, document and app properties; deterministic
    repairs apply to touched parts only.

The principle: an own, small engine for the package operations, libraries
only as generators -- every apply changes exactly what the plan asks for,
self-checked before the atomic write: `verify` on the output (only
triggers the input already carried and pptc cannot repair may stay,
`W_INPUT_DEFECT`), the **content guard** (every touched slide against
its source: its elements, texts, pictures, charts, notes, animations,
transition, comments, groups and connector geometry change only where an
op asked) and the **byte guard** (every part of every untouched slide
against the input). Any finding is `E_INTEGRITY`, and the deck stays as
it was.

## Design Decisions

- **Kernel CLI.** Reads are commands, writes are data. An agent is better at
  producing one schema-validated JSON document than at sequencing a dozen
  correct shell invocations -- one validation pass surfaces all errors at
  once, and there is exactly one write schema to maintain.
- **Slides from the deck's own layouts.** `slide.add` builds the new slide
  from the deck's embedded layout (placeholders cloned, named
  `PptcPh-<idx>`), so it keeps working on an existing deck with no side
  file -- a deck is self-contained. `--template` on `apply` only checks
  that the template's layouts equal the deck's.
- **Two-phase apply.** Every op is a pure plan transformer; the engine session
  interprets the finished plan. `--dry-run` is "plan without commit", not a
  separate code path.
- **No silent first-match.** Ambiguous titles, ambiguous placeholder keys and
  unknown refs are errors with candidate lists -- determinism beats
  convenience.

See [ARCHITECTURE.md](ARCHITECTURE.md) for the layer model and data flow, and
[DEPLOY.md](DEPLOY.md) for building and delivering releases.

## Development

```
npm install         # dependencies
npm test            # build + vitest (unit, golden, integration, contract)
npm run lint        # eslint (incl. TSDoc) + tsc --noEmit
npm run build       # esbuild bundle -> dst/pptc.mjs
npm run plugin:sync # rebuild + copy the bundle into the plugin (+ both VERSION files)
npm run skill:zip   # plugin:sync + the skill ZIPs of a release
node scripts/ci-smoke.mjs        # smoke apply through the built bundle (as CI runs it)
node scripts/bench.mjs [runs]    # wall-clock time of a trivial apply
node scripts/version-bump.mjs <major|minor|patch>
```

CI (GitHub Actions) runs lint, the test suite and the smoke apply on
Linux, Windows and macOS with Node.js 20.

**Maintainer tools (`scripts/dev/`).** Not part of pptc, the skills or
CI, never run at runtime; the generators and the PowerPoint checks need
macOS with Microsoft PowerPoint, which they drive through AppleScript on
presentations they create themselves (PowerPoint runs sandboxed, so they
work in a gitignored folder of the working copy it was granted access to).

- **The animation effect catalogue** (`src/core/anim/catalogue.ts`) is
  generated, never edited: `node scripts/dev/anim-gen.mjs probe`, `gen`
  and `reopen` (PowerPoint creates one slide per effect x option in new
  presentations, closing each after saving), then
  `node scripts/dev/anim-extract.mjs` (the catalogue and the oracle
  fixture `test/fixtures/anim/oracle.json`); `anim-dump.mjs` dumps the
  generated timings for inspection.
- **The transition catalogue** (`src/core/anim/transition-catalogue.ts`)
  is made the same way: `node scripts/dev/trans-gen.mjs gen` and
  `reopen` (PowerPoint writes one slide per entry effect of its scripting
  dictionary, plus durations and advances), then
  `node scripts/dev/trans-extract.mjs` (the catalogue and
  `test/fixtures/anim/transitions-oracle.json`).
- **Check decks**: `node scripts/dev/anim-check.mjs`, `trans-check.mjs`
  and `explain-check.mjs <out-dir>` build the check decks of the
  animation ops, the transitions and Morph, and `anim.explain` (one slide
  per feature, and one explainer built as the skill instructs) with the
  built CLI on the neutral fixture.
- **Video check**: `node scripts/dev/video-check.mjs <deck>...` has
  PowerPoint export each deck as a movie and extracts frames and contact
  sheets for a look (`video-frames.swift`, AVFoundation of the system).
- **Round trip**: `node scripts/dev/roundtrip-check.mjs <deck>...` has
  PowerPoint open each check deck (after `pptc verify --strict`), save it
  as a presentation of its own and as a PDF, compares `pptc state --level
  full` of the deck and of PowerPoint's save (normalising only what
  PowerPoint rewrites: package, part names, ids, media names, comment
  times, the shown text of date and slide-number fields) and has pptc
  edit PowerPoint's save.

## Packaging & Distribution

Three channels, all with the neutral template only:

- **Plugin marketplace** in this repo -- Claude Code and the Claude app
  install the `ppt` plugin (both skills, the bundled pptc) from it
  directly.
- **GitHub release assets**, built by `npm run skill:zip`: `ppt.zip` and
  `ppt-prepare.zip` (a stand-alone skill folder each; the shared
  `plugin/meta/control.md` is inlined into its `SKILL.md`, since there is
  no `../../meta` beside it) for upload into the Claude app, and
  `ppt-skills-<version>.zip` (`skills/ppt`, `skills/ppt-prepare`,
  `meta/control.md` -- the plugin layout) for marketplace owners.
- **npm**: the pptc CLI as `@brusdeylins/pptc`.

In-house distributions that bundle company templates live in a
downstream company repo that vendors this plugin and overlays its own
templates.

Templates are richer with a sidecar: put `<name>.md` next to `<name>.potx`
(layout-role map, footer pattern, design constraints) and it is picked up
alongside, so `tpl describe`/the skill get the template-specific
knowledge automatically.

### Versioning & release rule

`package.json` holds the single version (CLI and skills); each skill carries a
`VERSION` file written by `plugin:sync`. The plugin version of a company
marketplace is owned by that marketplace. `pptc` has no update check or
self-update: updates reach users through the marketplace, a skill ZIP or
`npm install -g @brusdeylins/pptc`. See [DEPLOY.md](DEPLOY.md) for the release
checklist. Lint and the test suite must be green before any push.

## License

MIT -- Copyright (c) 2026 Matthias Brusdeylins
