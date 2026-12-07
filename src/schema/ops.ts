/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  schema/ops: Zod schemas for the ops document, the single write interface
**  of pptc. Every mutation -- from a one-word title fix to building a whole
**  deck -- is a list of ops validated against these schemas before the first
**  byte of the deck is touched.
*/

import { z } from "zod"
import { AnimSequenceSchema, AnimStepSchema, BackgroundSchema, CellAlignSchema, ChartDataPatchSchema, ColorSchema, ColumnGapSchema, DashSchema, DateFieldSchema, ElementAddressSchema,
    ElementSchema, ExplainDefaultsSchema, ExplainStepSchema, FocusSchema, FramePatchSchema, HyperlinkSchema, RichTextSchema, TableBandingSchema, TableStyleSchema, TextColumnsSchema,
    TextStringSchema, TransitionAdvanceSchema, TransitionSchema, TransparencySchema, XmlStringSchema, ZOrderSchema, FillSchema,
    GlowSchema, RadiusSchema, ShadowSchema } from "./payloads.js"

/**
 *  Slide selector grammar:
 *  `id:N` (canonical sldId) | `title:...` (exact, must be unique) |
 *  `index:N` (zero-based position) | `$ref` (slide created earlier in the
 *  same ops document) | bare digits (shorthand for `index:N`).
 */
export const SlideSelectorSchema = z
    .string()
    .regex(/^(id:\d+|title:.+|index:\d+|\$[A-Za-z][A-Za-z0-9_-]*|\d+)$/,
        "expected 'id:N', 'title:...', 'index:N', '$ref' or a bare index")

/**
 *  Placeholder address inside `slide.fill`: the numeric OOXML `idx`, or a
 *  semantic key as reported by `tpl describe` ("title", "subtitle"), or a
 *  kind:idx combination like "image:14".
 */
export const PlaceholderKeySchema = z
    .string()
    .regex(/^(\d+|title|subtitle|body(:\d+)?|image(:\d+)?|text:\d+)$/,
        "expected a placeholder idx, 'title', 'subtitle', 'body', 'image:N' or 'text:N'")

/**  Content assigned to a single placeholder by `slide.fill`.  */
export const PlaceholderFillSchema = z.object({
    /**  rich or plain text content (text placeholders)  */
    text: RichTextSchema.optional(),
    /**  path of an image file to insert (picture placeholders)  */
    image: z.string().min(1).optional(),
    /**  how the image takes the placeholder frame: `crop` (default) covers
         it and cuts the overhang off centered, `contain` keeps the frame
         and fits the whole image inside it (the rest stays empty),
         `stretch` distorts it to fit  */
    fit: z.enum(["crop", "contain", "stretch"]).optional(),
    /**  `crop`: which part of the image stays visible (default: the
         centre)  */
    focus: FocusSchema.optional(),
    /**  append instead of replacing existing content  */
    append: z.boolean().optional()
}).strict().refine((f) => f.text !== undefined || f.image !== undefined,
    "a placeholder fill needs 'text' or 'image'")
    .refine((f) => f.fit === undefined || f.image !== undefined, "'fit' needs an 'image'")
    .refine((f) => f.focus === undefined || (f.image !== undefined && (f.fit ?? "crop") === "crop"), "'focus' needs an 'image' cropped "
        + "to the placeholder (fit 'crop', the default)")

/**  A PowerPoint section name (unique in the deck).  */
export const SectionNameSchema = XmlStringSchema.min(1).max(255)

/**  Shared shape of the `fill` payload used by slide.add and slide.fill.  */
const fillProps = {
    placeholders: z.record(PlaceholderKeySchema, PlaceholderFillSchema).optional(),
    /**  the speaker notes: plain text (a line per paragraph) or
         paragraphs with runs as shape text takes them (bold, italic,
         colour, bullets, levels, ...)  */
    notes: RichTextSchema.optional(),
    footer: TextStringSchema.optional(),
    /**  the slide's own background: a colour, a picture, a gradient, or
         "layout" (the layout's again)  */
    background: BackgroundSchema.optional(),
    /**  hide ("Hide Slide", `show="0"`) or show the slide; omitted leaves the
         current visibility untouched (kept slides keep their hidden state)  */
    hidden: z.boolean().optional(),
    /**  show the slide number (`true`: the layout's slide-number placeholder
         with its field) or remove it (`false`); omitted leaves it as it is  */
    slideNumber: z.boolean().optional(),
    /**  show the date (`true`: the layout's date placeholder with its
         field, updating in the layout's format; `{format: "datetime4"}`
         updating in that format; `{fixed: "1 December 2026"}` a date that
         never changes) or remove it (`false`); omitted leaves it as it is  */
    date: DateFieldSchema.optional(),
    /**  start a PowerPoint section of this name at the slide (created if
         missing): it runs up to the next section start, so a slide inside
         a section splits it  */
    section: SectionNameSchema.optional(),
    /**  the slide's transition (how it enters in the slide show):
         `{type, dir?, by?, duration?, advance?: {click?, after?}}` in place
         of the one it has, `"none"` removes it; omitted leaves it as it is  */
    transition: TransitionSchema.optional()
}

/**  Op: add a new slide based on a template layout.  */
export const SlideAddSchema = z.object({
    op: z.literal("slide.add"),
    /**  layout address: zero-based index or exact layout name  */
    layout: z.union([z.number().int().min(0), z.string().min(1)]),
    /**  document-local name to address this slide in later ops via `$ref`  */
    ref: z.string().regex(/^[A-Za-z][A-Za-z0-9_-]*$/).optional(),
    /**  zero-based insert position; appends when omitted  */
    at: z.number().int().min(0).optional(),
    ...fillProps
}).strict()

/**  Op: fill placeholders, notes, footer or background of an existing
     slide, or change its layout.  */
export const SlideFillSchema = z.object({
    op: z.literal("slide.fill"),
    slide: SlideSelectorSchema,
    /**  change the slide's layout (PowerPoint's Layout menu), before the
         fields below: zero-based index or exact layout name. Placeholders
         matched by type and idx keep their content; the op's placeholder
         fills and every later op address the new layout's placeholders  */
    layout: z.union([z.number().int().min(0), z.string().min(1)]).optional(),
    ...fillProps
}).strict()

/**  Op: remove a slide.  */
export const SlideRmSchema = z.object({
    op: z.literal("slide.rm"),
    slide: SlideSelectorSchema
}).strict()

/**  Op: move a slide to a new zero-based position.  */
export const SlideMoveSchema = z.object({
    op: z.literal("slide.move"),
    slide: SlideSelectorSchema,
    to: z.number().int().min(0)
}).strict()

/**  Op: duplicate a slide; the copy is inserted after the source.  */
export const SlideCopySchema = z.object({
    op: z.literal("slide.copy"),
    slide: SlideSelectorSchema,
    ref: z.string().regex(/^[A-Za-z][A-Za-z0-9_-]*$/).optional()
}).strict()

/**  the fields of el.add besides its slide  */
const elAddFields = {
    elements: z.array(ElementSchema).min(1)
}

/**  Op: add free elements (table, chart, textbox, shape, image, connector).  */
export const ElAddSchema = z.object({
    op: z.literal("el.add"),
    slide: SlideSelectorSchema,
    ...elAddFields
}).strict()

/**  the fields of el.rm besides its slide  */
const elRmFields = {
    name: ElementAddressSchema
}

/**  Op: remove a named element from a slide (a group's child by its
     path).  */
export const ElRmSchema = z.object({
    op: z.literal("el.rm"),
    slide: SlideSelectorSchema,
    ...elRmFields
}).strict()

/**  A table cell value of `el.set` rows: rich text or a plain value.  */
const RowCellSchema = z.union([RichTextSchema, z.number(), z.boolean()])

/**  the fields of `el.set` that change something  */
const EL_SET_FIELDS = [ "text", "frame", "fill", "transparency", "border", "borderPt", "dash", "shadow", "glow", "radius",
    "fontColor", "altText", "title",
    "hyperlink", "image", "cells", "addRows", "removeRows", "addCols", "removeCols", "style", "banding", "data", "zOrder",
    "rename", "columns", "columnGap", "focus" ] as const

/**  the fields of an el.set cell that change something  */
const CELL_FIELDS = [ "text", "fill", "color", "bold", "align" ] as const

/**  the fields of el.set besides its slide  */
const elSetFields = {
    name: ElementAddressSchema,
    /**  new text (placeholders, textboxes, shapes); keeps the first
         paragraph's and run's format where the new text sets none  */
    text: RichTextSchema.optional(),
    /**  move, resize or rotate: the given keys change, the others stay  */
    frame: FramePatchSchema.optional(),
    /**  fill (placeholders, textboxes, shapes): a solid colour -- it
         keeps the element's transparency -- or a gradient  */
    fill: FillSchema.optional(),
    /**  transparency of the solid fill in percent (0 opaque - 100
         invisible): of the new `fill`, else of the element's own  */
    transparency: TransparencySchema.optional(),
    /**  outline colour -- solid or a gradient -- and width in pt (also
         pictures and connectors)  */
    border: FillSchema.optional(),
    borderPt: z.number().positive().optional(),
    /**  dash style of the outline (also pictures and connectors)  */
    dash: DashSchema.optional(),
    /**  shadow and glow (placeholders, textboxes, shapes, pictures);
         `none` removes them  */
    shadow: ShadowSchema.optional(),
    glow: GlowSchema.optional(),
    /**  corner radius of a rounded shape in inches or `full`  */
    radius: RadiusSchema.optional(),
    /**  color of every text run (placeholders, textboxes, shapes)  */
    fontColor: ColorSchema.optional(),
    /**  alt text (`cNvPr@descr`) and title (`cNvPr@title`) of any element;
         an empty string removes them  */
    altText: XmlStringSchema.optional(),
    title: XmlStringSchema.optional(),
    /**  click target of the whole element (placeholders, textboxes,
         shapes, pictures): a URL or a slide link; an empty string removes it  */
    hyperlink: z.union([ HyperlinkSchema, z.literal("") ]).optional(),
    /**  replace the image of a picture or a filled picture placeholder; the
         frame and animations stay, the image is cropped centered to fit the
         frame (an image of unknown size stretches)  */
    image: z.string().min(1).optional(),
    /**  table: set cell texts and formats by 0-based grid position
         (header row 0): the text keeps the cell's format, a `fill`
         (with its `transparency`) replaces the cell's, its text then
         contrasting with it (`dk1`/`lt1`) unless `color` is given  */
    cells: z.array(z.object({
        row: z.number().int().min(0),
        col: z.number().int().min(0),
        text: RichTextSchema.optional(),
        fill: ColorSchema.optional(),
        /**  transparency of `fill` in percent (0-100)  */
        transparency: TransparencySchema.optional(),
        color: ColorSchema.optional(),
        bold: z.boolean().optional(),
        align: CellAlignSchema.optional()
    }).strict().refine((c) => CELL_FIELDS.some((f) => c[f] !== undefined),
        `a cell needs at least one of ${CELL_FIELDS.join(", ")}`)
        .refine((c) => c.transparency === undefined || c.fill !== undefined,
            { message: "'transparency' needs a 'fill'", path: [ "transparency" ] })).min(1).optional(),
    /**  table: insert rows at a 0-based row position (default: append);
         they take the format of the neighbouring body row: the row above
         (the first body row at 1, below the header row 0; the first row
         at 0)  */
    addRows: z.object({
        at: z.number().int().min(0).optional(),
        rows: z.array(z.array(RowCellSchema).min(1)).min(1)
    }).strict().optional(),
    /**  table: remove rows by 0-based index (before addRows and cells)  */
    removeRows: z.array(z.number().int().min(0)).min(1).optional(),
    /**  table: insert columns at a 0-based column position (default:
         append) -- `cols`: one array per new column with one value per
         row from the top (header row first), or `count` empty columns;
         they take the format and width of the neighbouring column (the
         one to the left; the first column at 0), the frame widens  */
    addCols: z.object({
        at: z.number().int().min(0).optional(),
        cols: z.array(z.array(RowCellSchema).min(1)).min(1).optional(),
        count: z.number().int().min(1).optional()
    }).strict().refine((a) => (a.cols !== undefined) !== (a.count !== undefined), "addCols needs either 'cols' or 'count'")
        .optional(),
    /**  table: remove columns by 0-based index (after removeRows, before
         addRows); the frame narrows by their width  */
    removeCols: z.array(z.number().int().min(0)).min(1).optional(),
    /**  table: the table style (built-in name or GUID, or the deck's) --
         the cells' own fills, borders, text colours and bold go, so the
         style shows; applied after rows and columns, before `cells`.
         A textbox, shape or connector: its design style (`card`, `pill`,
         `glass`, `heading-rule`; `plain` changes nothing) -- the fields
         given beside it win  */
    style: TableStyleSchema.optional(),
    /**  table: the table style options (header row, total row, first and
         last column, banded rows and columns); the given flags change  */
    banding: TableBandingSchema.optional(),
    /**  chart: new data in el.add's vocabulary -- `categories` and series
         `values` (category charts; without `categories` the chart keeps
         its own), series `x`/`y`/`size` (scatter, bubble); the chart's
         type, formatting and embedded workbook follow  */
    data: ChartDataPatchSchema.optional(),
    /**  stacking order of any element: `front`/`back` to the top/bottom,
         `forward`/`backward` one element up/down (op order counts)  */
    zOrder: ZOrderSchema.optional(),
    /**  a new name of the element (`cNvPr@name`, as the selection pane
         shows it): later ops address it by this name; a name another
         element of the slide (or of the group) is addressed by fails  */
    rename: XmlStringSchema.min(1).max(255).optional(),
    /**  text columns of a placeholder, textbox or shape (1-16; 1: one
         column again) and the gap between them in inches  */
    columns: TextColumnsSchema.optional(),
    columnGap: ColumnGapSchema.optional(),
    /**  a picture: which part of its image stays visible -- the image
         cut anew to cover the frame (with `image`: the new one)  */
    focus: FocusSchema.optional()
}

/**  an el.set needs a field that changes something  */
const EL_SET_NEEDS = `el.set needs at least one of ${EL_SET_FIELDS.join(", ")}`

/**  Op: change a named element on a slide in place (a group's child by
     its path) -- its text, frame, style, alt text, picture, table
     cells/rows, chart data, stacking order or name; each field is checked
     against the element's type.  */
export const ElSetSchema = z.object({
    op: z.literal("el.set"),
    slide: SlideSelectorSchema,
    ...elSetFields
}).strict().refine((op) => EL_SET_FIELDS.some((f) => op[f] !== undefined), EL_SET_NEEDS)

/**  a text.replace string: within one paragraph, so no line break  */
const ReplaceStringSchema = XmlStringSchema.refine((v) => !/[\r\n]/.test(v),
    "text.replace works within a paragraph -- no line break (\\n, \\r)")

/**  Op: find and replace plain text across the deck or on one slide --
     shapes, placeholders and table cells, the speaker notes on request;
     fields (slide number, date) never.  */
export const TextReplaceSchema = z.object({
    op: z.literal("text.replace"),
    find: ReplaceStringSchema.min(1),
    replace: ReplaceStringSchema,
    /**  only this slide; the whole deck when omitted  */
    slide: SlideSelectorSchema.optional(),
    /**  match upper/lower case exactly (default false)  */
    matchCase: z.boolean().optional(),
    /**  match whole words only (default false)  */
    wholeWord: z.boolean().optional(),
    /**  also replace in the speaker notes (default false)  */
    notes: z.boolean().optional()
}).strict()

/**  Op: rename a PowerPoint section.  */
export const SectionRenameSchema = z.object({
    op: z.literal("section.rename"),
    from: SectionNameSchema,
    to: SectionNameSchema
}).strict()

/**  Op: remove a PowerPoint section; its slides stay and join the previous
     section (the next one when it was the first).  */
export const SectionRmSchema = z.object({
    op: z.literal("section.rm"),
    name: SectionNameSchema
}).strict()

/**  Op: overlay picture placeholders with visible image-prompt boxes.  */
export const ImgPromptsSchema = z.object({
    op: z.literal("img.prompts"),
    slide: SlideSelectorSchema,
    /**  prompt text per picture-placeholder idx, or one prompt for all  */
    prompts: z.union([TextStringSchema, z.record(z.string().regex(/^\d+$/), TextStringSchema)])
}).strict()

/**  Op: set document properties -- standard core fields and/or arbitrary
     custom name/value pairs (stored in docProps/custom.xml, so they travel
     inside the .pptx and survive PowerPoint round-trips).  */
export const MetaPropsSchema = z.object({
    op: z.literal("meta.props"),
    set: z.object({
        title: XmlStringSchema.optional(),
        author: XmlStringSchema.optional(),
        subject: XmlStringSchema.optional(),
        keywords: XmlStringSchema.optional(),
        category: XmlStringSchema.optional(),
        comments: XmlStringSchema.optional(),
        /**  arbitrary custom document properties (name→value); a value
             may be empty to clear the visible content of a property  */
        custom: z.record(XmlStringSchema.min(1), XmlStringSchema).optional()
    }).strict()
}).strict()

/**  Op: append one effect to a slide's animation sequence (the main
     sequence, or the one a click on an element starts) -- effects come in
     op order, as the Animation Pane lists them; an existing timeline
     keeps every effect it has.  */
export const AnimAddSchema = AnimStepSchema.extend({
    op: z.literal("anim.add"),
    slide: SlideSelectorSchema,
    on: AnimSequenceSchema.optional()
}).strict()

/**  Op: a slide's animation sequence as one list of effects: appended to
     it (`append`), or in place of every effect it has (`replace`).  */
export const AnimSetSchema = z.object({
    op: z.literal("anim.set"),
    slide: SlideSelectorSchema,
    on: AnimSequenceSchema.optional(),
    mode: z.enum([ "append", "replace" ]),
    steps: z.array(AnimStepSchema)
}).strict().refine((op) => op.mode === "replace" || op.steps.length > 0, "anim.set append needs at least one step")

/**  Op: remove animation effects of a slide -- all of them, those of one
     sequence (`on`), those of one element (`target`), or both.  */
export const AnimClearSchema = z.object({
    op: z.literal("anim.clear"),
    slide: SlideSelectorSchema,
    on: AnimSequenceSchema.optional(),
    target: ElementAddressSchema.optional()
}).strict()

/**  Op: an explainer animation -- steps in plain terms (show, hide,
     highlight, dim, undim, move, send, say), one click each, expanded
     into the effects of a sequence (the main one, or the one a click on
     an element starts): appended to it (`append`), or in place of every
     effect it has (`replace`); what the steps say goes into the speaker
     notes. A send's arrival ring is a helper element pptc adds off the
     slide (`PptcRipple`).  */
export const AnimExplainSchema = z.object({
    op: z.literal("anim.explain"),
    slide: SlideSelectorSchema,
    on: AnimSequenceSchema.optional(),
    mode: z.enum([ "append", "replace" ]),
    steps: z.array(ExplainStepSchema).min(1),
    defaults: ExplainDefaultsSchema.optional()
}).strict()

/**  One change of slide.morph on the copy: an el.add, el.set or el.rm
     without its slide.  */
export const MorphChangeSchema = z.discriminatedUnion("op", [
    z.object({ op: z.literal("el.add"), ...elAddFields }).strict(),
    z.object({ op: z.literal("el.set"), ...elSetFields }).strict()
        .refine((op) => EL_SET_FIELDS.some((f) => op[f] !== undefined), EL_SET_NEEDS),
    z.object({ op: z.literal("el.rm"), ...elRmFields }).strict()
])

/**  Op: the next state of a slide for a Morph transition -- the slide
     copied (inserted right after it, without its animations), the
     changes applied to the copy in order, the copy given the Morph
     transition: PowerPoint morphs every element the two slides share
     (same name; `!!name` forces a pair) from the old state into the new.  */
export const SlideMorphSchema = z.object({
    op: z.literal("slide.morph"),
    /**  the slide whose state the copy starts from  */
    from: SlideSelectorSchema,
    /**  document-local name of the copy for later ops (`$ref`)  */
    ref: z.string().regex(/^[A-Za-z][A-Za-z0-9_-]*$/).optional(),
    /**  el.add / el.set / el.rm payloads (without `slide`) applied to the
         copy in order  */
    changes: z.array(MorphChangeSchema).optional(),
    /**  what morphs: whole objects (default), words or characters  */
    by: z.enum([ "object", "word", "char" ]).optional(),
    /**  duration of the Morph in seconds (default 1)  */
    duration: z.number().positive().max(59.99).optional(),
    /**  how the slide show leaves the copy (default: on click)  */
    advance: TransitionAdvanceSchema.optional()
}).strict()

/**  Op: add a review comment to a slide (PowerPoint's modern, threaded
     comments), or a reply to one of its comments. The author is the
     person the comment shows -- never invented: ask the user.  */
export const CommentAddSchema = z.object({
    op: z.literal("comment.add"),
    slide: SlideSelectorSchema,
    /**  the comment's text (a line per paragraph)  */
    text: TextStringSchema.min(1).refine((t) => t.trim() !== "", "a comment needs text"),
    /**  the author's name as PowerPoint shows it  */
    author: XmlStringSchema.min(1).max(255).refine((t) => t.trim() !== "", "a comment needs its author's name"),
    /**  the author's initials (default: the first letters of the name)  */
    initials: XmlStringSchema.min(1).max(16).optional(),
    /**  reply to the slide's comment of this 0-based index, as `state`
         lists the slide's comments  */
    replyTo: z.number().int().min(0).optional()
}).strict()

/**  Op: group elements of one level -- the slide's top-level elements,
     or the children of one group -- under a new name; none moves on the
     slide, the group lies where the frontmost of them lay.  */
export const ElGroupSchema = z.object({
    op: z.literal("el.group"),
    slide: SlideSelectorSchema,
    /**  the elements by name or group path (at least two)  */
    els: z.array(ElementAddressSchema).min(2),
    /**  the group's name, as later applies address it  */
    name: XmlStringSchema.min(1).max(255)
}).strict()

/**  Op: ungroup a group: its children take its place (one level up),
     none moves on the slide.  */
export const ElUngroupSchema = z.object({
    op: z.literal("el.ungroup"),
    slide: SlideSelectorSchema,
    /**  the group by name or path  */
    el: ElementAddressSchema
}).strict()

/**  Any single op, discriminated by the `op` field.  */
export const OpSchema = z.discriminatedUnion("op", [
    SlideAddSchema, SlideFillSchema, SlideRmSchema, SlideMoveSchema,
    SlideCopySchema, SlideMorphSchema, ElAddSchema, ElRmSchema, ElSetSchema,
    ImgPromptsSchema, MetaPropsSchema, TextReplaceSchema, SectionRenameSchema, SectionRmSchema,
    AnimAddSchema, AnimSetSchema, AnimClearSchema, AnimExplainSchema, CommentAddSchema, ElGroupSchema, ElUngroupSchema
])

/**  The ops document: optional revision lock plus the ordered op list.  */
export const OpsDocumentSchema = z.object({
    /**  optimistic lock: must equal the deck's current `rev` when given  */
    expectRev: z.string().optional(),
    ops: z.array(OpSchema).min(1)
}).strict()

/**  Inferred op types (single source of truth: the schemas above).  */
export type Op = z.infer<typeof OpSchema>
export type OpsDocument = z.infer<typeof OpsDocumentSchema>
export type SlideAddOp = z.infer<typeof SlideAddSchema>
export type SlideFillOp = z.infer<typeof SlideFillSchema>
export type PlaceholderFill = z.infer<typeof PlaceholderFillSchema>
export type ElSetOp = z.infer<typeof ElSetSchema>
export type TextReplaceOp = z.infer<typeof TextReplaceSchema>
export type SectionRenameOp = z.infer<typeof SectionRenameSchema>
export type SectionRmOp = z.infer<typeof SectionRmSchema>
export type AnimAddOp = z.infer<typeof AnimAddSchema>
export type AnimSetOp = z.infer<typeof AnimSetSchema>
export type AnimClearOp = z.infer<typeof AnimClearSchema>
export type AnimExplainOp = z.infer<typeof AnimExplainSchema>
export type SlideMorphOp = z.infer<typeof SlideMorphSchema>
export type CommentAddOp = z.infer<typeof CommentAddSchema>
export type ElGroupOp = z.infer<typeof ElGroupSchema>
export type ElUngroupOp = z.infer<typeof ElUngroupSchema>
export type MorphChange = z.infer<typeof MorphChangeSchema>

/**  All op names, used by `pptc schema` for enumeration.  */
export const OP_NAMES = [
    "slide.add", "slide.fill", "slide.rm", "slide.move", "slide.copy", "slide.morph",
    "el.add", "el.rm", "el.set", "img.prompts", "meta.props", "text.replace",
    "section.rename", "section.rm", "anim.add", "anim.set", "anim.clear", "anim.explain", "comment.add", "el.group", "el.ungroup"
] as const
