# pptc Architecture

## Layer model

Dependencies point strictly downward; no module knows a layer above it.

```
cli/        entry, dispatch, envelope rendering, exit-code mapping
  ↓
commands/   one module per command -- thin orchestration only
  ↓
engine/     OOXML adapters: reader, in-place engine, PptxGenJS element
            builders, package-wide steps, self-verify, content guard
  ↓
core/       pure domain logic: model, selectors, ops planning,
            geometry→semantics, lint
  ↓         (no I/O, no engine types -- purity enforced by the module graph)
infra/      file system, payload resolution, hashing, version constant,
            arg parsing, error taxonomy
```

`schema/` (the Zod payload and ops schemas) sits beside `infra/` as a
second leaf: every layer above may import it, it imports nothing but zod.

## Modules

| Module | Responsibility |
|---|---|
| `cli/main.ts` | dispatch, one JSON envelope on stdout, exit codes |
| `cli/help.ts` | usage text and the per-command detailed help registry |
| `commands/*` | per-command orchestration (5-40 lines each); `apply.ts` owns `executeOps`, the single write path also used by `new` and the sugar commands |
| `schema/payloads.ts` | Zod: rich text, table, chart, frame, elements |
| `schema/ops.ts` | Zod: the 19 ops and the ops document |
| `core/model.ts` | engine-free domain model (Frame, Layout, DeckState, ...) |
| `core/selector.ts` | selector grammar `id:/title:/index:/$ref` + resolver |
| `core/describe/*` | pure geometry→semantics: position bands, ASCII minimap, capacity model, Markdown narration |
| `core/lint.ts` | capacity lint over the describe model (a paragraph with an explicit size in lines of that size, a placeholder's text columns as columns of lines of a column's width), the overlap, font-size and guide lints (`W_OFF_GUIDE`: element edges against the `contentArea` -- inner guides take gutters, a band between two horizontal guides outside it holds source lines --), the slide bounds of a table el.set resized (`W_OFF_SLIDE`) |
| `core/ops/registry.ts` | op contract (`plan(ctx, op)`) and the MutationPlan model (entries, sections, resolved slide links); a slide's work is ONE step list (`SlidePlanEntry.steps`, the `SlideStep` union: `relayout`, `replace`, `remove`, `fill`, `edit`, `background`, `band`, `notes`, `add`, `zOrder`, `route`, `anim`, `group`, `ungroup`) filed by `fileStep`/`fileBand` -- see [The slide pass](#the-slide-pass-one-step-list) --; the work by kind (`fills`, `edits`, `elements`, `zOrder`, `footer`, ...) are read-only views of it; an existing element is named in the steps by its key (`elementKey`: a top-level shape's full name, a group child's path of full names), as the slide had it before the document -- an el.set `rename` keeps the key (`SlidePlanEntry.renamed` maps it to the new name), the engine finds an element a step renamed, grouped or ungrouped by its key |
| `core/ops/address.ts` | element addresses: a top-level element by name (exactly or as the prefix of a generated `<name>-<uuid>`), a group's child by its path -- one resolver (`resolveElement`, `candidates`) for el.set, el.rm and connector ends (and the animation ops to come): the names as the document leaves them (renames), the removed elements left out, the tree as the document's regroups leave it (`plannedTree`: a formed group's members -- existing and planned -- its children, an ungrouped group's children in its place, every element keeping its key; `liesIn`, `descendantsOf`, `topPlanned`); the check of a new name (`checkRename`) |
| `core/ops/anim.ts` | `anim.add`, `anim.set`, `anim.clear`: each step's effect checked against the catalogue (an unknown effect, option or parameter names the valid ones), its target and a trigger resolved like el.set's addresses, a paragraph or chart part against the element's text and data as the document leaves them; filed as `anim` steps; `W_ANIM_STATIC` for an exit effect on an element over text; `planTrims` (after the whole document): an element whose text (el.set, slide.fill) or chart data (el.set) an op sets gets the paragraph, series and category counts the document leaves it (`SlidePlanEntry.trims`) -- its effects on the parts beyond go at the end of the slide pass, those of the input and the planned ones no clear removes anyway reported (`W_ANIM_DROPPED`, naming an effect that starts on click once the first effect of its click goes -- the slide's sequences as the document leaves them, `anim-seq.ts` `sequenceEffects`) |
| `core/ops/anim-seq.ts` | a slide's animation sequences as the document leaves them so far: the elements an animation op names, resolved (`resolveAnim`); the effects of each sequence (`sequenceEffects`: the input's, the cleared ones out, the planned ones in) with where a motion path leaves its element (`SeqEffect.move`: absolute lines and curves, else the reason it is not followed) and whether a transparency dims it; `dropAnimsOf` drops the planned effects and triggered sequences of what an el.rm removes (a send's arrival with its packet) |
| `core/ops/group.ts` | `el.group` (elements of one level -- existing by key, planned ones -- filed as a `group` step under a key no element has, `\u0002group:<op>`) and `el.ungroup` (an unanimated group, existing or formed: an `ungroup` step with its children's keys and the ids of what lies in it); later ops address the regrouped elements through `address.ts` `plannedTree`; the guard's ids follow later regroups and removals (`core/ops/elements.ts` `removeElements`: a formed group removed as its members) |
| `core/ops/comments.ts` | `comment.add`: a review comment or a reply (by the index of the slide's comment as `state` lists them, the document's earlier comments counting on) filed on the plan entry (`SlidePlanEntry.comments`); a slide with classic comments takes none |
| `core/ops/transition.ts` | a `transition` field (slide.add, slide.fill, slide.morph) checked against the transition catalogue (an unknown transition or option names the valid ones) and planned for the engine (`SlidePlanEntry.transition`; null keeps the slide's own) |
| `core/ops/explain.ts` | `anim.explain`: the steps (show, hide -- an item with an effect of its own --, highlight, dim, undim, move, send, say, wait) expanded deterministically into anim.set steps -- one click group per step (`wait`: after the previous one with a delay), its effects `with` the first --, each planned by `planStep` (catalogue, targets, paragraphs); the visibility of every element and paragraph checked from its first show or hide (as PowerPoint plays it; appended steps from what the sequence leaves visible); a colour highlight's way back to the element's own fill at the next step; a move filed with a `motion` (by, to, along a connector) whose path the engine draws (appended: from the end of the element's last motion path in the sequence -- `anim-seq.ts` `SeqEffect.move`, absolute lines and curves, else `E_SCHEMA`); every motion path smooth or `linear` (`PlannedAnimStep.ease`); a send as the packet's entrance, its path from the connector's start (`motion` `send`, the frame kept), its exit and the arrival after the travel time -- a pulse of the element the connector's end is glued to, or a ring of the sequence's helper (`PptcRipple`, `ripple.ts`; its jump a `motion` `ripple`), the step's highlights on arrival; a sent element only ever sent, the dimmed state checked; the `[n]` paragraphs of the speaker notes (a `notes` step: the managed paragraphs of the sequence replaced or continued, the others kept, an earlier text.replace of the notes taken in); `W_ANIM_STATIC` for a move ending over text of an element that stays (its last effect in the sequence that moves it no exit -- the engine takes each sequence's end picture alike: another sequence's exit does not count), text counted by the box it takes in its frame (`elements.ts` `coveredText`, `core/geometry.ts` `textBox`: estimated from its lines, font size, anchoring, alignment and margins; a placeholder's whole frame) -- the engine checks the moves along a connector the same way |
| `core/ops/ripple.ts` | the lifecycle of anim.explain's arrival-ring helpers, one per sequence (`PptcRipple`, a trigger's `PptcRipple <trigger>`): found by name and make (`rippleHelpers`: a shape without text and fill, wholly off the slide -- a user's element of such a name is none), added off the slide on first use, reused (to the front again, recoloured on request), renamed along with a renamed trigger (`adoptRippleHelper`), removed with the timeline that animated it -- a Morph copy, a replacing explainer without rings (`dropRippleHelpers`), an el.rm, anim.clear or anim.set replace that leaves it without a ring (`dropIdleRippleHelpers`); `dropRingsOf`: the rings an earlier apply wrote of a packet an el.rm removes -- read back as the ring directly after its send (`anim-seq.ts` `sendsOf`) -- go by an `anim` clear with `nth` (their positions among the helper's input effects of the sequence; the engine removes them by the slide's effects as the pass found them) |
| `core/ops/morph.ts` | `slide.morph` (copy right after the source, its `anim` steps dropped and an `anim` clear filed, the `[n]` notes paragraphs anim.explain wrote of every sequence dropped (`explain.ts` `dropExplainNotes`), the changes planned by el.add/el.set/el.rm on the copy, the Morph transition) and `planMorphs`: after the whole document, per slide with a planned Morph its pairing with the slide before it (`!!` names, same full name and type, same type and content; charts cross-fade) as `MutationPlan.morphs` (`result.morph`), and `W_MORPH_UNMATCHED` |
| `core/anim/transition-catalogue.ts` | GENERATED by `scripts/dev/trans-extract.mjs` from the decks PowerPoint created (`scripts/dev/trans-gen.mjs`): per transition and option PowerPoint's effect element and its fallback, the default option and duration of PowerPoint's menu |
| `core/anim/transitions.ts` | the transition catalogue as ops and state read it: a transition by name and option (with the valid values), an effect element back to its name, the menu duration |
| `core/anim/catalogue.ts` | GENERATED by `scripts/dev/anim-extract.mjs` from the decks PowerPoint created (`scripts/dev/anim-gen.mjs`): per type, effect and direction PowerPoint's own effect XML (target and ids as placeholders, frequent fragments as tokens), its preset, default duration and build entry |
| `core/anim/effects.ts` | the catalogue as ops and state read it: an effect by name and option (with the valid values), a preset back to its name, what an effect takes (colour, amount, path, duration) |
| `core/ops/connectors.ts` | glued connectors in the plan: an el.add connector's `{el, side}` ends resolved to the elements they glue to (`PlannedElement.glue`), the `route` steps an el.set frame files for the connectors glued to the moved element (or lying in a moved group) -- connectors glued in PowerPoint too (`W_CONNECTOR_UNROUTED` for a geometry without known sites) --, the unglue of an el.rm (`W_CONNECTOR_UNGLUED`) |
| `core/geometry.ts` | pure plane geometry of an OOXML transform: a point of a shape or of a group's child space mapped to its parent and back (scale, offset, flips, rotation), a child's frame on the slide, the connection sites of the preset geometries pptc glues to, and the route of a connector (preset, box, rotation, flips, adjustment), the estimated box of a text in its frame (`textBox`) |
| `core/ops/*` | one plan transformer per op (slide-add, slide-edit, elements, el-set, replace, sections) |
| `core/ops/el-set.ts` | `el.set`: every field checked against the element's type; a planned element's spec is patched, an existing element gets an `edit` step; a table style is resolved to its GUID (`core/table-styles.ts`); a `zOrder` becomes a `zOrder` step of the slide (in op order with el.add's `add` steps) |
| `core/ops/el-set-table.ts` | el.set on tables: existing tables modelled through the document (rows, columns, merges, header row, sizes) so cell, row and column addresses fail at plan time; a planned table's payload patched in the engine's order |
| `core/ops/el-set-chart.ts` | el.set `data` on charts: checked against an existing chart's cached data (after the data planned for it), patched into a planned chart |
| `core/ops/replace.ts` | `text.replace` with sequence semantics: the content planned so far is replaced and counted while planning, the slide's existing content is left to the engine with what earlier ops replaced or removed excluded |
| `core/text-replace.ts` | the plain-text find/replace over runs shared by planner and engine: a match may span runs, the first touched run takes the replacement, emptied runs go |
| `core/ops/fill-common.ts` | the shared fill payload (placeholders, notes, footer, background, hidden) planned identically for `slide.add` and `slide.fill`; text into a placeholder whose slot holds a picture, table or chart fails (`E_SCHEMA`, after a layout change of the document too); a fill's text supersedes an earlier el.set text of the placeholder; the band model: a footer, slide-number or date field becomes a `band` step -- the layout's band placeholders are known per layout (`DeckState.layoutBands`) --, the steps addressing the slide's own placeholder of that type before and after it address what it leaves (band tag), their text gives way to the layout's copy or a footer text, `false` drops them |
| `core/ops/relayout.ts` | the layout change of a kept slide (`slide.fill` `layout`): its placeholders matched to the new layout's by type and idx (same idx first, then in idx order; the footer band by type), what the engine does to each one (retarget with the new frame or its own, keep an unmatched one with content -- frame from the old layout, a fresh idx on collision --, remove an empty one), `PptcPh-<idx>` names following the idx with every planned reference; the plan's read model of the slide switches to the new layout (`SlidePlanEntry.relayout`), so the op's fills and later ops address it; the new layout's placeholders the slide lacks come empty (the footer band excepted); the connectors glued to a placeholder the new layout moves are routed anew (`connectors.ts` `planReroutes`) |
| `core/table-grid.ts` | the HTML-like grid of a table payload with merged cells (positions, column count, plan-time checks) |
| `core/table-styles.ts` | PowerPoint's 74 built-in table styles (name and fixed GUID, verified against Microsoft's list and LibreOffice's predefined styles) and the resolution of a style name or GUID -- built in or defined in the deck's `ppt/tableStyles.xml` -- to the `a:tableStyleId` GUID, and back to a name |
| `core/ops/sections.ts` | sections in the plan: modelled on first use (the deck's sections, entries filed by the engine's rule), then section starts (`section` fill field: splits, "Default Section"), `section.rename`, `section.rm`, and added/copied/moved slides joining their predecessor's section |
| `core/ops/planner.ts` | registry assembly, rev check, whole-document planning, slide links (`slide:SEL`) resolved against the plan after the whole document, the trims of elements whose text or chart data shrinks (`planTrims`) |
| `engine/reader.ts` | read-only OOXML: TemplateInfo, DeckState, rev hashing; rich text read back only where it carries formatting (`paragraphs`; speaker notes as `notesParagraphs`, where a bullet or level counts too); per slide, outside the `state` output, the placeholder slots and the largest font size and paragraph alignment of every textbox and autoshape (`textFacts`, the text box estimate of `engine/text.ts` `textLayoutOf`, for the planner's lints) |
| `engine/seed.ts` | slides and decks from layouts: `slideFromLayout` (empty slide with cloned placeholders `PptcPh-<idx>`), `buildEmptyDeck` for `new` |
| `engine/inplace/engine.ts` | `runSession`: package repairs, slide structure, slide classification (touched, repairs), one pass per touched slide, slide list, package-wide steps, self-checks (verify, content guard, byte guard), atomic write; `preflight` for `--dry-run` |
| `engine/inplace/package.ts` | part-level package access; rel-graph clone under fresh names (`slide.copy`, transplanted parts) |
| `engine/inplace/slides.ts` | everything done to ONE slide in a single parse/serialize pass: the plan entry's steps replayed in order, one handler per step kind (`REPLAY`) -- a layout change, text.replace on the existing content, removals (with exactly their animation effects; a footer-band placeholder removed or set anew too), text, picture placeholders, el.set edits, background, footer/slide number/date (cloned from the layout with relationships of their own and a fresh shape id -- never one the pass removed --, in the deck language, the copies of one pass in the order footer, slide number, date), notes (an existing notes part keeps all but its body text; a new one is built from the notes master's placeholders), transplanted elements (entering the shape tree at their el.add's step), stacking moves --, then hyperlinks (URLs, and slide links to their target's output part with a slide jump), visibility, the transition (`engine/transition.ts`), links to removed slides, repairs |
| `engine/inplace/relayout.ts` | the planned layout changes on one slide DOM, before its other edits: placeholders retargeted (type, idx, frame dropped or written, a picture re-cropped the way it was fitted), kept or removed, the new layout's missing ones cloned empty (inheriting their frame; a fresh shape id, never one the slide's pass removed); the layout relationship points at the new layout |
| `engine/inplace/edits.ts` | the in-place changes of existing elements: el.set (text with the kept format, frame, fill, border, font color, alt text, click target, image swap; a table's rows and columns -- in the format and width of their neighbour, the frame following --, the row banding of a table banded by its own fills kept after row changes, its style (the cells' own fills, borders, colours and bold cleared) and style options, cell texts and formats -- text on a new fill by contrast; chart data: `chart-data.ts`) and text.replace on a slide's and its notes' text bodies, and in the SmartArt graphics it reaches (`replaceInSmartArt`: the node texts of the data part and, when they changed, the drawing cache's shapes alike) |
| `engine/inplace/repair.ts` | `clearAnimations` (anim.clear, anim.set replace: the effects of a sequence or an element, with what they leave empty); the repairs of the triggers `defects.ts` detects, on any part: duplicate/dead relationships, references to missing relationships (smallest valid removal, named -- inside a slide's timing its media node, effect or trigger sequence), duplicate shape ids (the first shape of an id keeps it, and its animations), animations of missing shapes; `dropAnimations`: the targeted removal of the animations of shapes that left a slide (effects, media nodes, trigger sequences, build entries; emptied groups and sequences pruned, a click group that lost its click effect starting with the next one, the timing only when nothing is left) |
| `engine/inplace/chart-data.ts` | el.set `data` on an existing chart: the caches of its part rewritten series by series (an empty point, `null`, cached as none), series cloned from the last one (next colour, fresh idx/order/unique id) or removed at the end, the formulas re-pointed on the chart's sheet (its data layout read from the old formulas: series in columns or rows), the embedded workbook handed to `workbook.ts`; a workbook it cannot rewrite stays (`W_CHART_WORKBOOK`); a series given `type`/`axis` moved by `chart-groups.ts` |
| `engine/inplace/workbook.ts` | the cells of a chart's embedded workbook: names, categories and values written (shared strings, styles of the neighbouring cells), the old ones and empty points emptied, shared strings no cell uses dropped (counts kept right), dimension, the table over the data and its column names, a stale calculation chain dropped; a table part no sheet lists (the generator's) dropped, on rewrite and at generation (`cleanWorkbook`) |
| `engine/smartart.ts` | the text of a SmartArt graphic: its nodes (points of type node/asst in the `parOf` tree from the document point, depth first) for `state`, the layout's name, and the drawing shapes that no longer show their node's text (`presOf`, for the content guard) |
| `engine/chart.ts` | the data of a chart part as cached: groups, series in plot order, names, categories, values, each series' type and axis -- read back by `state` and by the data update |
| `engine/chart-groups.ts` | the series of a chart on its groups and value axes: a series' type and axis read, and set in place (`placeSeries`: el.add's combination charts -- generated as a chart of one type -- and el.set `data` `type`/`axis`): the series rebuilt for its new group kind (index, order, name, data, labels, colour kept), groups created as PowerPoint writes them (areas behind columns behind lines), the secondary axes cloned from the primary ones (right, crossing at the maximum, hidden category axis, `axes.y2`) and dropped with their last series |
| `engine/inplace/transplant.ts` | `el.add`: one PptxGenJS deck per apply (one generator slide per target slide), shapes moved by object name with their parts, each with a fresh shape id -- never one the slide's pass removed (its effects go by that id at the end of the pass); a slide link PptxGenJS carried as a URL becomes a link marker again |
| `engine/text.ts` | DOM rich-text builder (`a:p`/`a:r`/`a:t`), every run with its `lang`; link markers of runs and whole elements; el.set's kept format (first paragraph's and run's properties, the given fields merged in); `\v` as a line break (`a:br`); bullet characters where the inherited list style shows none (a placeholder's style resolved level by level: slide, layout, master placeholder, master text style; the notes body's: notes master placeholder, `p:notesStyle`); character spacing, capitals, indents, tab stops, text columns -- on el.add's generated text too (`finishText`: PptxGenJS writes one `a:p` per paragraph, one `a:r` per non-empty run piece); a date placeholder's format or fixed date (`setDateField`); text.replace on a body's runs (fields and line breaks separate) |
| `engine/lang.ts` | the deck language of written text: `pptcDeckLang`, else the deck's default text language, else the first run language, else `en-US` |
| `engine/image-size.ts` | pixel size from image headers (PNG, JPEG, GIF, WebP, BMP, SVG) and the crop/contain/stretch fit of an image into a frame -- a crop at its focus (the point of the image kept visible), and the focus read back from a crop |
| `engine/elements.ts` | ElementSpec → PptxGenJS calls on a generator slide, and the finishing of its output for what PptxGenJS cannot write: theme colors (passed as hex tokens, turned into `a:schemeClr`), text without a color (a token whose fill is removed, so it inherits -- on a fill the theme's `dk1`/`lt1` by contrast), `\v` line breaks (soft breaks), one `a:pPr` per paragraph, picture crops, a scatter chart's x-axis format, an area chart's grouping, a table's style options and style (a styled table without pptc's own header format and cell borders) |
| `engine/post.ts` | package-wide steps: sweep unreferenced notes and stale presentation refs, doc props, asset GC, sections (the planned list written, or the deck's kept in step with the slide list), content types, app properties |
| `engine/defects.ts` | the repair triggers of a single part (duplicate or dead relationships, references to missing relationships, duplicate shape ids, animations of a slide targeting a missing shape, notes ownership) -- ONE rule set: the engine detects its input defects with it and repairs exactly these, verify reports them |
| `engine/verify.ts` | read-only integrity check: every XML part well-formed (strictly: characters XML 1.0 does not allow, raw or as a reference, fail too), the part rules of `defects.ts` on every part plus the package-level rules (slide list, content types, notes 1:1, app properties, orphans, a slide's animations: unique time node ids, every build entry with its effect, every effect on a paragraph, series or category on one its shape has (`timing-range`; a copy carries an input's stale effect as an input defect); a slide's transition: at most one, in schema order, both branches of its `mc:AlternateContent` with a transition, the prefixes a choice requires declared, the `mc:Ignorable` prefixes declared; modern review comments: every author in the authors part, every id once in the deck, the comment part named by the slide's extension list); backs `pptc verify` and the self-verify before every write (`E_INTEGRITY`) |
| `engine/guard.ts` | content self-check and byte guard before every write: every effect of a touched slide's animations keeps its XML, sequence, order and build entry unless its element left, an anim op removed it or an op shrank the text or chart data it animates a part of (`beyond`: exactly the effects on parts the element no longer has; `nth`: exactly the ring helper's effects at the given positions among its effects of a sequence -- the rings of a removed packet), a slide no animation op touches gains none (`SlideExpect.timing`); a slide's transition keeps its XML unless an op sets it or a repair of a dead reference changes it (`SlideExpect.transition`); each touched slide must keep its notes and related parts (images, charts, embeddings) unless an op changes them -- a chart whose data an el.set rewrote may change, with its workbook, by the slide's relationship id -- the SmartArt parts whose text a text.replace changed only in their runs, every drawing shape that showed its node's text still showing it -- an image swap declares exactly its new image (by content hash) and the old ones that may go -- counted as a multiset, so images moved or exchanged between pictures are checked in any op order --, a removed footer-band placeholder (or one a layout change removed) the images it showed; notes may change only where an op set them or a text.replace counted a replacement in them --, the groups an op forms and ungroups (the members in one group of its name, an ungrouped group gone, what lay in it kept; no other group of the slide dissolved, no group of a name no op forms), the review comments of a slide an op comments on (or a copy) are compared one by one -- exactly the planned comments and replies come, every other comment and reply keeps its XML (slide monikers aside; a copy's by their places, its ids its own) --, every connector keeps its geometry and glue unless the plan routes it anew or gives it a frame (by shape id; it may only lose the glue to a shape that left the slide), the ring helper of anim.explain the plan adds is there exactly once and one it removes is gone (`SlideExpect.helpers`; its removal keeps the assets checked), layouts/masters must not change (`E_INTEGRITY`) |
| `engine/comments.ts` | review comments between OOXML and the read model: modern comments (`p188:cmLst` per slide, authors by GUID in the authors part related from the presentation) with replies and status, classic ones (`p:cmLst`, authors by number) |
| `engine/inplace/groups.ts` | el.group and el.ungroup on one slide DOM: a new group where the frontmost member lay, its child space its box (the members keep their transforms); an ungrouped group's children in its place, its transform baked into theirs (`core/geometry.ts` `bakeChild`) |
| `engine/inplace/comments.ts` | comment.add after the slide list is written (a comment names its slide by sldId): the authors part (an author once by name), the slide's modern comment part (relationship, content type, the slide's extension naming it), comments and replies as PowerPoint writes them (GUID, creation time, the slide moniker with the slide's creation id -- given one when it has none); a slide copy given a creation id of its own (derived, unique in the deck) and its comments retargeted to the copy with GUIDs of their own; the input's comments with the GUID of an earlier slide's comment (pptc 1.2 copies) given fresh ones before the edits, such a copy a creation id of its own when it carries an earlier slide's and its comments' monikers retargeted to it (`renewDuplicateIds`, W_REPAIRED; the guard compares them by their places, exactly the renewed GUIDs free) |
| `engine/inplace/motion.ts` | the paths of `anim.explain`'s moves from the slide as it lies when the step replays: offsets from the element's place in fractions of the slide (`p:animMotion`, origin `layout`), each from where the element's earlier moves left it (per pass; an appended explainer's first move from the end of the sequence's last motion path, `PlannedMotion.from`), along a connector's corners (`core/geometry.ts` `connectorPath`: straight and bentConnector2-5 with their adjustments, flipped, rotated, in groups) or its curves (`connectorCurve`: curvedConnector2/3 as cubic `C` segments) -- the first such move putting the element's centre on the connector's start (`PlannedMotion.first`; not when a motion path of the slide moves it already -- another sequence's, or the one appended to: it crosses to the start, `from`, as `explain.ts` `moveStart` decides); a send's path along the connector from the element's own place, a ring's jump to the centre of the element a packet arrives at (its end point when glued to nothing) |
| `engine/timing.ts` | a slide's animations as flat effect lists and back: `appendEffects` nests effects as PowerPoint does (click groups, time groups delayed by the end of the last one, the main sequence's first group starting with the slide, interactive sequences on a trigger shape, build groups per shape and their `bldP`/`bldGraphic`, template durations scaled, colour, amount, path, repeat, rewind, auto-reverse; ids above the highest one), `readTiming` reads the effects back (start, target, timing, spec when the catalogue knows the preset) |
| `engine/background.ts` | a slide's own background (`p:bg`) between OOXML and the form slide.fill `background` takes: a colour, a picture (cropped to the slide at its focus, stretched or tiled), a linear or radial gradient written as PowerPoint writes them, removed for the layout's, read back for `state` |
| `engine/transition.ts` | a slide's transition between OOXML and the flat form: `transitionXml` writes it as PowerPoint does (speed `spd` for 0.5/0.75/1 s, `p14:dur` otherwise; an `mc:AlternateContent` when the effect or the duration needs a newer reader, the fallback without the duration and with PowerPoint's fallback effect), `writeTransition` puts it in place of the old one after the colour mapping (a sound kept), `readTransition` reads it back for `state` |
| `engine/anim-state.ts` | the flat lists in the form `anim.set` takes, for `state`: targets by element address, parts, seconds, defaults left out, one effect per paragraph folded into `paragraph: "each"` |
| `engine/xfrm.ts` | the transforms of a slide's elements as DOM facts: an element's own `a:xfrm` (a graphic frame's `p:xfrm`, a group's with its child space), the groups it lies in, its frame on the slide |
| `engine/inplace/connectors.ts` | glued connectors and groups on one slide DOM: an el.add connector made a `p:cxnSp` glued to its elements (`a:stCxn`/`a:endCxn`, the site of a side; `auto` facing the other end), a glued connector routed between its ends as they lie (a free end stays), the glue to shapes that left the slide dropped, a group child's slide frame converted into its group's coordinates, the group's box fitted to its children |
| `engine/xml.ts` | shared XML DOM helpers: parse/serialize, OOXML namespaces, element queries (descendants, direct children by name or namespace), relationship references, escaping |
| `engine/parts.ts` | the OPC layer below every engine module: case-insensitive part names, relationships read through the DOM, the relationship-type taxonomy, content types, part removal, asset GC, layout order, and `PartAllocator`: every fresh part name, relationship id, sldId and shape id of an apply |
| `infra/args.ts` | `util.parseArgs` wrapper with usage errors |
| `infra/errors.ts` | `PptcError` with stable codes and the exit-code table |
| `infra/fs.ts` | `@file`/stdin payloads, atomic write, scratch dir, hashing |
| `infra/version.ts` | the CLI version constant |

## Data flow: `apply`

```
args        --ops @file → raw JSON
schema      OpsDocumentSchema.parse           → E_SCHEMA with issue paths
reader      DeckState + deck layouts (+ template layouts when --template)
planner     rev check → per-op plan transformers → MutationPlan; slide
            links resolved against the plan after the whole document
lint        capacity, overlap, font and guide warnings (E_LINT under --strict)
            ── everything above is side-effect-free; --dry-run stops here ──
repair      repair triggers of the input outside the slides (presentation,
            masters, layouts, themes), slide parts outside the slide list
            and comments with an earlier slide's comment GUID are repaired
            first (W_REPAIRED) -- before the engine writes
structure   in place: kept slides stay where they are, copies are cloned
            from the unchanged input, new slides come from the deck's own
            layout parts; fresh names and ids from the PartAllocator
touch       a kept slide is touched when an op edits or (un)hides it, it
            links to a removed slide, or its content carries repair triggers
            or a notes part of another slide (W_REPAIRED, engine/defects);
            new and copied slides are always touched; untouched slides are
            never written
generate    PptxGenJS renders every el.add element of the apply into one
            in-memory deck
slides      repairs of the slide's other parts (notes, charts, ...), then
            one pass per touched slide: its step list replayed in order
            (see below), then the animations of the shapes that left,
            the effects on parts an element no longer has (its text or
            chart data shrank: `SlidePlanEntry.trims`), text.replace in
            the notes, hyperlinks (slide links to the output part of
            their target), visibility, the transition, links to removed
            slides, repairs
package     sldIdLst (kept ids, fresh ids for new and copied slides), the
            review comments (they name their slide by sldId), removed
            slides and links to them, then engine/post.ts: notes sweep, doc
            props, asset GC, sections (planned: written with the output
            ids; else kept in step), content types, app properties
verify      self-check the produced bytes against the known repair triggers,
            every touched slide against its source (content guard) and every
            part of every untouched slide against the input (byte guard); any
            finding the input did not already carry aborts with
            E_INTEGRITY, nothing is written (inherited: W_INPUT_DEFECT)
write       tmp file + rename (atomic), re-read → rev.after + ref→id map
```

## The slide pass: one step list

The planner turns the ops of a document into one step list per slide
(`SlidePlanEntry.steps`); the planner's own model of the slide (the
stacking order the overlap lint sees, the table and chart models, the
title, what a text.replace must leave out) and the engine replay the same
list in the same order. A step kind is one member of the `SlideStep`
union and one handler in the engine's replay table
(`engine/inplace/slides.ts` `REPLAY`); the replay loop does not know the
kinds.

| Step | From | The engine |
|---|---|---|
| `relayout` | slide.fill `layout` | retargets, keeps or removes placeholders, clones the new layout's missing ones |
| `replace` | text.replace | replaces in the content the slide carried before the apply, leaving out what earlier ops replaced or removed; the notes at the end of the pass |
| `remove` | el.rm | removes the shape; its references and animations go |
| `fill` | slide.add/slide.fill placeholders | writes the text, or a picture into a picture placeholder |
| `edit` | el.set on an existing element | applies the fields (text with the kept format, frame, table, chart data, ...) |
| `background` | slide.fill `background` | the slide's own background -- a colour, a picture in a media part of its own (cropped at its focus), a gradient, or none (the layout's); the last one counts |
| `band` | `footer`, `slideNumber`, `date` | the slide's own placeholder goes, the layout's copy comes in front -- the copies of one pass in the order footer, slide number, date; without one on the layout the slide keeps its own (a footer text goes into it) |
| `notes` | `notes` | the notes body (the last one counts) |
| `add` | el.add, img.prompts | the generated element enters in front (the first `add` brings the slide's generated shapes in), then moves by its `zOrder`; a glued or elbow/curved connector becomes a `p:cxnSp`, glued and routed |
| `zOrder` | el.set `zOrder` | moves an existing shape or a planned element |
| `route` | el.set `frame` of an element connectors are glued to | routes the connector anew between its ends as they lie at that step |
| `group` | el.group | wraps the members (found by key, or the generated shapes) in a new group; later steps find them and the group by their keys |
| `ungroup` | el.ungroup | puts the group's children in its place, the group's transform baked into them; later steps find them by their keys |
| `anim` | anim.add, anim.set, anim.clear, anim.explain | appends effects to a sequence (the targets' shape ids as they are at that step; the written elements follow a shape a repair renumbers; a move of anim.explain gets its path from the slide as it lies, `engine/inplace/motion.ts`), or removes effects of a sequence or element with the groups, sequences and build entries they leave empty |

A step is filed where its op comes, except where the ops' contract
files it ahead (`fileStep`, `fileBand`):

- `relayout` and `replace` read the slide as it came: they go ahead of
  every other step, in op order (a layout change renames the names the
  earlier steps hold, `PptcPh-<idx>`);
- a `fill` rewrites its placeholder's content: it goes ahead of the steps
  addressing that placeholder -- an earlier el.set's other fields format
  the text it leaves, the el.set's text gives way --, a fill of a
  placeholder removed earlier ahead of the removal;
- a `band` step goes ahead of the stacking steps and of the steps
  addressing the slide's placeholder of its type, which it tags
  (`band`): they address what the band step leaves -- the layout's copy,
  named as the layout names it, else the slide's own by name; a band
  step set anew takes the place of the earlier one of its type (unless a
  removal of that placeholder lies between);
- a `remove` goes ahead of the stacking steps (they count the shapes that
  remain), the fills of its element along.

So the stacking steps always count the shapes the content steps leave,
and two ops meeting on one element compose in op order. Animation steps
are filed where their op comes: an effect animates its element as the
earlier steps left it (added, renamed, moved), a later el.rm takes it
along (`dropAnimsOf` in the plan, the engine's removal of a shape's
effects at the end of the pass).

## Engine constraints (why it is built this way)

- **In place, not rebuilt.** 1.0.x rebuilt the whole deck through
  pptx-automizer on every apply; its count-based, slide-local part and id
  allocation moved media, notes, OLE objects, theme overrides, SmartArt,
  tags, links and sections between slides. The in-place engine touches only
  what the plan asks for: an untouched slide's parts are never parsed for
  writing, renamed or re-serialized, and the byte guard proves it on every
  apply.
- **One allocator.** Every fresh part name continues above the highest
  number of its family in the whole package, every relationship id is a
  fresh `rIdPptc<N>`, every sldId is above every id of the input deck (an
  id removed in the same apply is never re-used; across applies the next id
  is the highest one in use plus one, as in PowerPoint -- `--rev` guards
  against stale `id:` selectors). Nothing is ever named from a count.
- **Slides from the deck's own layouts.** A new slide is the layout's
  placeholders cloned onto an empty slide (normalized names `PptcPh-<idx>`;
  footer, slide-number and date placeholders WITH their layout content).
  Decks always carry their masters/layouts (`new` bakes them in from the
  template), so no layout is ever imported; `--template` on `apply` only
  checks that the template's layouts equal the deck's.
- **Copies own their parts.** `slide.copy` clones the slide with its notes,
  charts (with workbook, colors, style), embeddings, SmartArt, tags,
  comments and theme overrides under fresh names; media, the layout and
  external targets stay shared (media are immutable).
- **Links and sections point at plan entries.** A slide link resolves to
  a plan entry after the whole document, a section holds plan entries;
  the engine maps them to the output part and sldId the entry gets, so
  new, copied and moved slides need no second pass. PptxGenJS never
  writes a slide link (its `{slide: N}` would point at a generator slide).
- **PptxGenJS generates, the engine places.** All `el.add` elements of an
  apply are rendered into one PptxGenJS deck; each shape is moved into its
  target slide by its `<name>-<uuid>` object name, with the parts it
  references copied under fresh names. `pptxgenjs` is pinned exactly
  (4.0.1) so generated XML stays stable. What PptxGenJS cannot write is
  finished on its output before the move (`engine/elements.ts`): theme
  colors go in as hex tokens no element uses and come out as
  `a:schemeClr`, text without a color goes in as such a token whose fill
  is then removed (PptxGenJS would color it black), a paragraph keeps one
  `a:pPr`, pictures get their crop, a scatter chart's x axis its own
  number format.
- **Repairs where pptc writes, and on package parts.** BOM stripping,
  absolute-to-relative targets and repair-trigger fixes happen on touched
  slides only; a slide whose input carries repair triggers counts as
  touched, is repaired and reported (`W_REPAIRED`). Parts outside every
  slide's content (presentation, masters, layouts, themes, package rels,
  document properties, custom XML) are repaired on every apply before the
  engine writes, and kept consistent (content types, app properties).
  Fresh part names never reuse a name a relationship already points at,
  dead or alive.
- **One rule set for defects.** `engine/defects.ts` defines the repair
  triggers of a part once; the engine detects input defects with it,
  `inplace/repair.ts` repairs exactly these, `verify.ts` reports them. A
  new trigger is added there, with its repair in `repair.ts`. A dead
  reference takes down the smallest element that keeps the XML valid (a
  link, a picture bullet or fill, an extension, a sound, else its shape);
  `W_REPAIRED` names what was removed.
- **Relationships through the DOM.** Relationships, content types and the
  slide list are read and written through the DOM (`parts.ts`
  `relTargets`/`readRels`/`relMap`), never by regex over raw XML --
  attribute quoting and spelling vary between producers. A duplicate
  relationship id resolves to its first relationship everywhere. Only
  `docProps/app.xml` is edited as text (element content, no attributes).
  Part names are resolved case-insensitively by every accessor
  (`findPart`), as OPC demands, and percent-escaped targets resolve to
  their part. XML parts are decoded as UTF-8 or UTF-16 by their byte-order
  mark. Findings carry their rule and part (`defects.ts` `Finding`), so the
  baseline below recognizes an inherited trigger whatever its wording.
- **Only the engine's own triggers block a write.** The output is verified
  against every known repair trigger; a finding the input deck already
  carried and pptc cannot repair (a slide listed twice, malformed custom
  XML, ...) stays as it was and is reported (`W_INPUT_DEFECT`) -- only
  findings the apply would add (by rule and part, counted) fail with
  `E_INTEGRITY`. A repair returns the relationships only the content it
  removed used; the content guard leaves exactly those out.
- **Deterministic, with four named exceptions.** The same input deck
  and ops document write the same part content: ids and part names come
  from the allocator, chart colours from the colour cycle, a copy's
  creation id from its part and ids. What must be unique by nature is
  not: the `-<uuid>` suffix of a generated element's name (an address
  matches the name before it), and a review comment's GUID and creation
  time (`engine/inplace/comments.ts`; PowerPoint tells comments apart by
  the GUID and orders them by the time -- the comments of one apply a
  millisecond apart in op order), and the GUID of a comment author new
  to the deck (`ppt/authors.xml`). Tests and the round trip compare them
  masked.
- **stdout is shielded during the engine pass.** A library may log via
  `console.log`; the engine diverts console output to stderr so the
  one-JSON-envelope contract on stdout holds.

## Extending: a new op

1. Add the Zod schema in `schema/ops.ts` and include it in `OpSchema` /
   `OP_NAMES`.
2. Create the plan transformer in `core/ops/` fulfilling `OpHandler`
   (`plan(ctx, op)` rewrites the MutationPlan; never touch files).
3. Register it in `core/ops/planner.ts` (`HANDLERS`).
4. If the op introduces a new *kind* of mutation of a slide, add a
   `SlideStep` member (`core/ops/registry.ts`, filed by `fileStep`) and
   its handler in the replay table of `engine/inplace/slides.ts`; a
   package-wide one goes to `engine/post.ts`.
5. Add a unit test for the transformer and extend the integration roundtrip.

## Testing strategy

- `test/unit/` -- pure core with geometry fixtures, no files; the timing
  oracle (`timing.test.ts`): every timing PowerPoint wrote for the
  catalogue (`test/fixtures/anim/oracle.json`) read into the flat list
  and written back must equal PowerPoint's byte for byte; the transition
  oracle (`transition.test.ts`): every transition PowerPoint wrote
  (`test/fixtures/anim/transitions-oracle.json`) read into the flat form
  and written back from the catalogue must equal PowerPoint's
- `test/golden/` -- `tpl describe` Markdown pinned as snapshot (the LLM-facing
  contract), and the engine results of fixed op sequences over all ten ops
  (per-slide fingerprints frozen from the 1.0.11 engine; the demo deck's and
  the private templates' goldens stay local in `private-templates/golden/`);
  the features of release 1.2 have their own scenario and snapshot
  (`features-1-2.test.ts`), those of release 1.3 too
  (`features-1-3.test.ts`: groups, glued connectors, dashes, renames on
  a crafted diagram slide; animations of every type and target,
  appended, cleared, replaced, removed and copied; transitions set,
  replaced, removed and copied, slide.morph series with the pairing;
  anim.explain on the diagram: a token along straight and elbow
  connectors, highlights, paragraph builds, waits, a trigger's
  explainer, re-runs, the notes; character and paragraph formats, text
  columns, date formats and rich notes; review comments; SmartArt
  text; combination charts added and regrouped in place; el.group and
  el.ungroup on the crafted diagram; slide backgrounds and crop focus)
- `test/integration/` -- real write path against the committed neutral
  template fixture, incl. all-or-nothing and rev semantics
- `test/integration/untouched.test.ts` -- every part of every untouched
  slide keeps its bytes across edits, additions, copies, moves and removals
- `test/integration/fuzz-semantic.test.ts` -- seeded random apply sequences
  against an expected model (title, notes, image, chart, OLE payload,
  section after section starts, renames and removals, sldId, textboxes and
  table after el.set and text.replace, slide-link targets after moves,
  copies and removals, the animations read back after anim ops and
  anim.explain (with its notes paragraph), el.rm, copies and renames,
  the transitions after the field, slide.morph and
  copies, rich notes, the character and paragraph formats and columns of
  textboxes, the frames of shapes grouped, moved as a group and
  ungrouped, review comments and replies) after every apply; long runs via
  `PPTC_FUZZ_ROUNDS` and `PPTC_FUZZ_SEEDS`
- `test/integration/stress.test.ts` -- agent-like sessions: many applies in
  a row covering every op kind and element type, plus seeded-random edit
  combinations (reproducible LCG); planner rejections are fine, a
  written-but-broken file is not
- `test/contract/` -- the built bundle's envelope shape, exit codes and the
  sugar/read-command happy paths
- `test/util/integrity.ts` -- the file-integrity validator asserting every
  written deck against the known PowerPoint "repair" triggers (well-formed
  XML, unique shape ids, no dead relationship targets, no dead/duplicate
  content-type overrides, full content-type coverage, resolvable sldIds).
  Every test that writes a deck runs `expectIntact`; the stress suite runs
  it after EVERY apply.

The fixture (`test/fixtures/neutral-template.pptx`) carries the eleven
standard Office layouts, five of them renamed to the role names the tests
use (DEFAULT blank, TITLE_SLIDE, CONTENT, TWO_COLUMN, PICTURE with a picture
placeholder), unique placeholder names per layout and passes `tpl validate`.
