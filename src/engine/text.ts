/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/text: build DrawingML rich text (`a:p`/`a:r`/`a:t`) from the
**  validated RichText payload, directly into a shape's txBody via DOM.
**  This is the write-side counterpart of reader's drawingText(). An
**  existing body may keep its first paragraph's and run's format for the
**  new text that sets none (el.set); `replaceInBody` is text.replace on a
**  body's runs.
*/

import type { Document, Element, Node } from "@xmldom/xmldom"
import { PptcError } from "../infra/errors.js"
import { inchToEmu } from "../core/model.js"
import { NS_A, childrenOf, colorElement, elements, firstElement, paragraphText } from "./xml.js"
import { gradientFill } from "./effects.js"
import type { TextLayout } from "../core/geometry.js"
import type { Paragraph, RichText, Run } from "../schema/payloads.js"
import { replaceRuns, type ReplaceSpec } from "../core/text-replace.js"
import type { DateSetting } from "../core/ops/registry.js"

/**  the format a body keeps for new text that sets none: its first
     paragraph's `a:pPr` and its first run's `a:rPr` (else the
     paragraph-end properties)  */
interface KeptFormat {
    pPr: Element | null
    rPr: Element | null
}

/**  marker attribute the engine replaces by a hyperlink relationship: a
     URL, or a slide link (`slide:SEL`) the plan resolved  */
export const HLINK_ATTR = "pptc-hlink"

/**
 *  Set or clear the click target of a whole shape or picture (`a:hlinkClick`
 *  in its `p:cNvPr`); the relationship is wired with the slide's other
 *  links.
 *
 *  @param shape - the shape or picture
 *  @param target - a URL or slide link, null or "" to remove the link
 */
export const setClickLink = (shape: Element, target: string | null): void => {
    const cNvPr = firstElement(shape, "p:cNvPr")
    if (cNvPr === null)
        return
    for (const old of childrenOf(cNvPr, [ "a:hlinkClick" ]))
        cNvPr.removeChild(old)
    if (target === null || target === "")
        return
    const hlink = (shape.ownerDocument as Document).createElementNS(NS_A, "a:hlinkClick")
    hlink.setAttribute(HLINK_ATTR, target)
    cNvPr.insertBefore(hlink, cNvPr.firstChild)
}

/**  normalize plain-string content into the paragraph form  */
const toParagraphs = (text: RichText): Paragraph[] =>
    typeof text === "string"
        ? text.split("\n").map((line) => ({ text: line }))
        : text

/**  text baseline shift of superscript and subscript runs, in 1/1000 %
     (PowerPoint's own values)  */
export const BASELINE = { superscript: 30000, subscript: -25000 }

/**  the schema order of the `a:rPr` children  */
const RPR_ORDER = [ "a:ln", "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill",
    "a:effectLst", "a:effectDag", "a:highlight", "a:uLnTx", "a:uLn", "a:uFillTx", "a:uFill", "a:latin", "a:ea",
    "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst" ]

/**  the schema order of the `a:pPr` children  */
const PPR_ORDER = [ "a:lnSpc", "a:spcBef", "a:spcAft", "a:buClrTx", "a:buClr", "a:buSzTx", "a:buSzPct", "a:buSzPts",
    "a:buFontTx", "a:buFont", "a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip", "a:tabLst", "a:defRPr", "a:extLst" ]

/**  the fills of a run (one at most)  */
const RUN_FILLS = [ "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill" ]

/**  the bullet kinds of a paragraph (one at most)  */
const BULLETS = [ "a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip" ]

/**  the bullet indent of a box without list-style bullets in EMU: 27 pt,
     as PowerPoint and PptxGenJS write it, one more per level  */
const BULLET_INDENT = 342900

/**  put a child into its place by the schema order of its parent, after
     removing the children of the given names  */
const place = (parent: Element, child: Element, order: string[], replaces: string[]): void => {
    for (const old of childrenOf(parent, replaces))
        parent.removeChild(old)
    const rank = order.indexOf(child.nodeName)
    parent.insertBefore(child, childrenOf(parent, order.slice(rank + 1))[0] ?? null)
}

/**  apply a run's own character format to run properties: on a fresh
     `a:rPr` a `false` underline or baseline states nothing, on kept
     properties (`merge`) it clears the kept one  */
const applyRunFormat = (doc: Document, rPr: Element, run: Partial<Run>, merge: boolean): Element => {
    if (run.bold !== undefined)
        rPr.setAttribute("b", run.bold ? "1" : "0")
    if (run.italic !== undefined)
        rPr.setAttribute("i", run.italic ? "1" : "0")
    if (run.underline === true)
        rPr.setAttribute("u", "sng")
    else if (run.underline === false && merge)
        rPr.setAttribute("u", "none")
    if (run.strike !== undefined)
        rPr.setAttribute("strike", run.strike ? "sngStrike" : "noStrike")
    const baseline = Number(rPr.getAttribute("baseline") ?? "0")
    if (run.superscript === true)
        rPr.setAttribute("baseline", String(BASELINE.superscript))
    else if (run.subscript === true)
        rPr.setAttribute("baseline", String(BASELINE.subscript))
    else if ((run.superscript === false && baseline > 0) || (run.subscript === false && baseline < 0))
        rPr.removeAttribute("baseline")
    if (run.size !== undefined)
        rPr.setAttribute("sz", String(Math.round(run.size * 100)))
    /*  `0` and `none` are stated: they undo what the text inherits  */
    if (run.charSpacing !== undefined)
        rPr.setAttribute("spc", String(Math.round(run.charSpacing * 100)))
    if (run.caps !== undefined)
        rPr.setAttribute("cap", run.caps)
    if (run.color !== undefined) {
        const fill = doc.createElementNS(NS_A, "a:solidFill")
        fill.appendChild(colorElement(doc, run.color))
        place(rPr, fill, RPR_ORDER, RUN_FILLS)
    }
    if (run.gradient !== undefined)
        place(rPr, gradientFill(doc, run.gradient), RPR_ORDER, RUN_FILLS)
    if (run.highlight !== undefined) {
        const highlight = doc.createElementNS(NS_A, "a:highlight")
        highlight.appendChild(colorElement(doc, run.highlight))
        place(rPr, highlight, RPR_ORDER, [ "a:highlight" ])
    }
    if (run.font !== undefined) {
        const latin = doc.createElementNS(NS_A, "a:latin")
        latin.setAttribute("typeface", run.font)
        place(rPr, latin, RPR_ORDER, [ "a:latin" ])
    }
    if (run.hyperlink !== undefined) {
        /*  the relationship id is assigned by the engine; mark with the URL  */
        const hlink = doc.createElementNS(NS_A, "a:hlinkClick")
        hlink.setAttribute(HLINK_ATTR, run.hyperlink)
        place(rPr, hlink, RPR_ORDER, [ "a:hlinkClick" ])
    }
    return rPr
}

/**  build the `a:rPr` run properties element (always: it carries the
     run's language); children in schema order: fill, highlight, latin,
     hlinkClick  */
const buildRunProps = (doc: Document, run: Partial<Run>, lang: string): Element => {
    const rPr = doc.createElementNS(NS_A, "a:rPr")
    rPr.setAttribute("lang", run.lang ?? lang)
    return applyRunFormat(doc, rPr, run, false)
}

/**  whether a run sets any character format of its own  */
const runFormatted = (run: Partial<Run>): boolean =>
    [ run.bold, run.italic, run.underline, run.strike, run.superscript, run.subscript, run.size, run.font,
        run.color, run.gradient, run.highlight, run.hyperlink, run.charSpacing, run.caps ].some((v) => v !== undefined)

/**  the kept run properties: a copy without links (they belong to the old
     text) and spelling marks, in the run's language, else the kept one,
     else the deck's  */
const keptRunProps = (doc: Document, kept: Element, lang: string | undefined, deckLang: string): Element => {
    const rPr = doc.createElementNS(NS_A, "a:rPr")
    for (let i = 0; i < kept.attributes.length; i++) {
        const attr = kept.attributes.item(i)
        if (attr !== null && attr.name !== "err")
            rPr.setAttribute(attr.name, attr.value)
    }
    for (const child of childrenOf(kept, RPR_ORDER.filter((name) => ![ "a:hlinkClick", "a:hlinkMouseOver", "a:extLst" ].includes(name))))
        rPr.appendChild(doc.importNode(child, true))
    rPr.setAttribute("lang", lang ?? kept.getAttribute("lang") ?? deckLang)
    return rPr
}

/**  the properties of a line break (`a:br`) inside a run: the run's own,
     without its click target  */
const breakProps = (rPr: Element): Element => {
    const props = rPr.cloneNode(true) as Element
    for (const link of childrenOf(props, [ "a:hlinkClick", "a:hlinkMouseOver" ]))
        props.removeChild(link)
    return props
}

/**  build the `a:r` text runs of one run; a vertical tab in its text is a
     line break inside the paragraph (`a:br` with the run's properties)  */
const buildRun = (doc: Document, run: Run, lang: string, kept: KeptFormat | null = null, own?: string): Element[] => {
    const rPr = kept?.rPr === null || kept?.rPr === undefined
        ? buildRunProps(doc, run, run.lang ?? own ?? lang)
        : runFormatted(run)
            ? applyRunFormat(doc, keptRunProps(doc, kept.rPr, run.lang ?? own, lang), run, true)
            : keptRunProps(doc, kept.rPr, run.lang ?? own, lang)
    const pieces = run.text.split("\v")
    const out: Element[] = []
    pieces.forEach((piece, i) => {
        if (i > 0) {
            const br = doc.createElementNS(NS_A, "a:br")
            br.appendChild(breakProps(rPr))
            out.push(br)
        }
        if (piece === "" && pieces.length > 1)
            return
        const r = doc.createElementNS(NS_A, "a:r")
        r.appendChild(rPr.cloneNode(true))
        const t = doc.createElementNS(NS_A, "a:t")
        t.appendChild(doc.createTextNode(piece))
        r.appendChild(t)
        out.push(r)
    })
    return out
}

/**  a spacing element (`a:lnSpc`, `a:spcBef`, `a:spcAft`) with its value  */
const spacing = (doc: Document, tag: string, unit: "a:spcPct" | "a:spcPts", val: number): Element => {
    const el = doc.createElementNS(NS_A, tag)
    const v = doc.createElementNS(NS_A, unit)
    v.setAttribute("val", String(Math.round(val)))
    el.appendChild(v)
    return el
}

/**  the run of a paragraph without runs: its text with the paragraph's
     character formatting  */
export const paragraphRun = (p: Paragraph): Run => ({
    text: p.text ?? "",
    ...(p.bold !== undefined && { bold: p.bold }),
    ...(p.italic !== undefined && { italic: p.italic }),
    ...(p.underline !== undefined && { underline: p.underline }),
    ...(p.strike !== undefined && { strike: p.strike }),
    ...(p.superscript !== undefined && { superscript: p.superscript }),
    ...(p.subscript !== undefined && { subscript: p.subscript }),
    ...(p.size !== undefined && { size: p.size }),
    ...(p.font !== undefined && { font: p.font }),
    ...(p.color !== undefined && { color: p.color }),
    ...(p.gradient !== undefined && { gradient: p.gradient }),
    ...(p.highlight !== undefined && { highlight: p.highlight }),
    ...(p.charSpacing !== undefined && { charSpacing: p.charSpacing }),
    ...(p.caps !== undefined && { caps: p.caps })
})

/**  the runs of a paragraph: its own, each taking the character fields
     of the paragraph it does not set itself, else one run of the
     paragraph's text  */
export const runsOf = (p: Paragraph): Run[] =>
    p.runs?.map((r) => {
        /*  a run's own colour or gradient replaces the paragraph's either  */
        const { color, gradient, ...inherited } = paragraphRun(p)
        return { ...inherited, ...(r.color === undefined && r.gradient === undefined && { ...color !== undefined && { color },
            ...gradient !== undefined && { gradient } }), ...r }
    }) ?? [ paragraphRun(p) ]

/**  what the list style a placeholder inherits gives one paragraph
     level: a bullet (character, picture or number) and a hanging indent  */
export interface StyleLevel {
    bullet: boolean
    hanging: boolean
}

/**  the inherited list style of a placeholder by paragraph level (0-8)  */
export type ListStyle = (lvl: number) => StyleLevel

/**  the level properties (`a:lvlNpPr`) of a list style, null when absent  */
const levelProps = (style: Element | null, lvl: number): Element | null =>
    style === null ? null : childrenOf(style, [ `a:lvl${lvl + 1}pPr` ])[0] ?? null

/**  the list style of a shape's text body, null when it has none  */
const ownListStyle = (shape: Element | null): Element | null => {
    const txBody = shape === null ? null : childrenOf(shape, [ "p:txBody" ])[0] ?? null
    return txBody === null ? null : childrenOf(txBody, [ "a:lstStyle" ])[0] ?? null
}

/**  the placeholder shapes of a layout or master  */
const placeholdersOf = (doc: Document | null): { sp: Element, ph: Element }[] => {
    const tree = doc === null ? null : firstElement(doc, "p:spTree")
    return (tree === null ? [] : childrenOf(tree, [ "p:sp" ])).flatMap((sp) => {
        const ph = firstElement(sp, "p:ph")
        return ph === null ? [] : [ { sp, ph } ]
    })
}

/**
 *  The list style a placeholder inherits, level by level: its own
 *  `a:lstStyle`, then the layout placeholder's (by idx, else by type),
 *  the master placeholder's (by type) and the master text style (title,
 *  body or other). The first level that states a bullet (or `a:buNone`)
 *  decides the bullet, the first that states an indent the hanging indent.
 *
 *  @param shape - the placeholder shape on the slide
 *  @param layout - the slide's layout DOM, null when unknown
 *  @param master - the layout's master DOM, null when unknown
 *  @returns the inherited list style
 */
export const placeholderListStyle = (shape: Element, layout: Document | null, master: Document | null): ListStyle => {
    const ph = firstElement(shape, "p:ph")
    const type = ph?.getAttribute("type") ?? "obj"
    const idx = ph?.getAttribute("idx") ?? "0"
    const typeOf = (el: Element): string => el.getAttribute("type") ?? "obj"
    const inLayout = placeholdersOf(layout)
    const layoutSp = (inLayout.find((p) => (p.ph.getAttribute("idx") ?? "0") === idx && typeOf(p.ph) === type)
        ?? inLayout.find((p) => (p.ph.getAttribute("idx") ?? "0") === idx)
        ?? inLayout.find((p) => typeOf(p.ph) === type))?.sp ?? null
    const kind = [ "title", "ctrTitle" ].includes(type) ? "title" : [ "dt", "ftr", "sldNum", "hdr" ].includes(type) ? type : "body"
    const masterSp = placeholdersOf(master).find((p) => typeOf(p.ph) === kind)?.sp ?? null
    const txStyles = master === null ? null : firstElement(master, "p:txStyles")
    const textStyle = txStyles === null ? null : childrenOf(txStyles, [
        kind === "title" ? "p:titleStyle" : kind === "body" ? "p:bodyStyle" : "p:otherStyle" ])[0] ?? null
    return chainedListStyle([ ownListStyle(shape), ownListStyle(layoutSp), ownListStyle(masterSp), textStyle ])
}

/**
 *  The list style the notes body of a notes slide inherits, level by
 *  level: its own `a:lstStyle`, the notes master's body placeholder's and
 *  the notes master's text style (`p:notesStyle`).
 *
 *  @param shape - the notes body placeholder
 *  @param master - the notes master DOM, null when unknown
 *  @returns the inherited list style
 */
export const notesListStyle = (shape: Element, master: Document | null): ListStyle => {
    const masterSp = placeholdersOf(master).find((p) => p.ph.getAttribute("type") === "body")?.sp ?? null
    return chainedListStyle([ ownListStyle(shape), ownListStyle(masterSp), master === null ? null : firstElement(master, "p:notesStyle") ])
}

/**  a list style from the list styles it inherits, the nearest first:
     the first level that states a bullet (or `a:buNone`) decides the
     bullet, the first that states an indent the hanging indent  */
const chainedListStyle = (chain: (Element | null)[]): ListStyle =>
    (lvl) => {
        const levels = chain.map((style) => levelProps(style, lvl)).filter((l): l is Element => l !== null)
        const bullet = levels.map((l) => childrenOf(l, BULLETS)[0]).find((b) => b !== undefined)
        const indent = levels.find((l) => l.hasAttribute("indent"))?.getAttribute("indent") ?? "0"
        return { bullet: bullet !== undefined && bullet.nodeName !== "a:buNone", hanging: Number(indent) < 0 }
    }

/**  apply a paragraph's bullet to its properties: `false` none, `"number"`
     a numbered list, `true` a bullet -- the list style's own where the
     placeholder's style shows one at the level, else a bullet character;
     a kept bullet character or picture stays. A bullet or number without
     a hanging indent (PptxGenJS and PowerPoint write a zero `marL` and
     `indent` for text without bullets) gets one: the list style's where
     it has one (the paragraph's own indent goes), else its own -- unless
     the style's own bullets have none.  */
const applyBullet = (doc: Document, pPr: Element, bullet: boolean | "number", style: StyleLevel): void => {
    if (bullet === false) {
        place(pPr, doc.createElementNS(NS_A, "a:buNone"), PPR_ORDER, BULLETS)
        return
    }
    if (pPr.hasAttribute("indent") ? Number(pPr.getAttribute("indent")) >= 0 : !style.hanging) {
        if (style.hanging) {
            pPr.removeAttribute("marL")
            pPr.removeAttribute("indent")
        }
        else if (!style.bullet) {
            pPr.setAttribute("marL", String(BULLET_INDENT * (Number(pPr.getAttribute("lvl") ?? "0") + 1)))
            pPr.setAttribute("indent", String(-BULLET_INDENT))
        }
    }
    if (bullet === "number") {
        const num = doc.createElementNS(NS_A, "a:buAutoNum")
        num.setAttribute("type", "arabicPeriod")
        place(pPr, num, PPR_ORDER, BULLETS)
        return
    }
    for (const old of childrenOf(pPr, [ "a:buNone", "a:buAutoNum" ]))
        pPr.removeChild(old)
    if (style.bullet)
        return
    if (childrenOf(pPr, [ "a:buChar", "a:buBlip" ]).length > 0)
        return
    if (childrenOf(pPr, [ "a:buSzTx", "a:buSzPct", "a:buSzPts" ]).length === 0) {
        const size = doc.createElementNS(NS_A, "a:buSzPct")
        size.setAttribute("val", "100000")
        place(pPr, size, PPR_ORDER, [])
    }
    const char = doc.createElementNS(NS_A, "a:buChar")
    char.setAttribute("char", "•")
    place(pPr, char, PPR_ORDER, [])
}

/**  the OOXML alignment of a tab stop  */
const TAB_ALIGN = { left: "l", center: "ctr", right: "r", decimal: "dec" } as const

/**  apply a paragraph's indents and tab stops to its properties: they
     take the place of what the properties (kept, or a bullet's hanging
     indent) state  */
const applyParagraphLayout = (pPr: Element, p: Paragraph): void => {
    const doc = pPr.ownerDocument as Document
    if (p.indent !== undefined)
        pPr.setAttribute("marL", String(inchToEmu(p.indent)))
    if (p.firstLine !== undefined)
        pPr.setAttribute("indent", String(inchToEmu(p.firstLine)))
    if (p.tabs !== undefined) {
        const list = doc.createElementNS(NS_A, "a:tabLst")
        for (const stop of p.tabs) {
            const tab = doc.createElementNS(NS_A, "a:tab")
            tab.setAttribute("pos", String(inchToEmu(stop.pos)))
            tab.setAttribute("algn", TAB_ALIGN[stop.align ?? "left"])
            list.appendChild(tab)
        }
        place(pPr, list, PPR_ORDER, [ "a:tabLst" ])
    }
}

/**
 *  Set the text columns of a text body (`a:bodyPr` `numCol`, `spcCol`):
 *  one column drops the attribute (PowerPoint's default), a gap of 0 too.
 *
 *  @param txBody - the text body
 *  @param columns - the number of columns, undefined to keep it
 *  @param gap - the gap between the columns in inches, undefined to keep it
 */
export const setColumns = (txBody: Element, columns: number | undefined, gap: number | undefined): void => {
    const bodyPr = childrenOf(txBody, [ "a:bodyPr" ])[0]
    if (bodyPr === undefined)
        return
    if (columns !== undefined) {
        if (columns === 1)
            bodyPr.removeAttribute("numCol")
        else
            bodyPr.setAttribute("numCol", String(columns))
    }
    if (gap !== undefined) {
        if (gap === 0)
            bodyPr.removeAttribute("spcCol")
        else
            bodyPr.setAttribute("spcCol", String(inchToEmu(gap)))
    }
}

/**
 *  Finish text a generator wrote from rich text (el.add through
 *  PptxGenJS) with what the generator cannot write: a paragraph's indents
 *  and tab stops, a run's character spacing, capitals and gradient. The generator
 *  writes one `a:p` per paragraph and one `a:r` per non-empty piece of a
 *  run (a vertical tab splits it), so the pieces map onto the runs in
 *  order; a body that does not match is left as it is.
 *
 *  @param txBody - the generated text body
 *  @param text - the rich text it was generated from
 */
export const finishText = (txBody: Element, text: RichText): void => {
    const doc = txBody.ownerDocument as Document
    const paragraphs = toParagraphs(text)
    const ps = childrenOf(txBody, [ "a:p" ])
    if (ps.length !== paragraphs.length)
        return
    paragraphs.forEach((p, i) => {
        const el = ps[i] as Element
        if (p.indent !== undefined || p.firstLine !== undefined || p.tabs !== undefined) {
            let pPr = childrenOf(el, [ "a:pPr" ])[0]
            if (pPr === undefined) {
                pPr = doc.createElementNS(NS_A, "a:pPr")
                el.insertBefore(pPr, el.firstChild)
            }
            applyParagraphLayout(pPr, p)
        }
        const pieces = runsOf(p).flatMap((run) => run.text.split("\v").filter((piece) => piece !== "").map(() => run))
        const rs = childrenOf(el, [ "a:r" ])
        if (rs.length !== pieces.length)
            return
        pieces.forEach((run, k) => {
            if (run.charSpacing === undefined && run.caps === undefined && run.gradient === undefined)
                return
            const rPr = childrenOf(rs[k] as Element, [ "a:rPr" ])[0]
            if (rPr === undefined)
                return
            applyRunFormat(doc, rPr, { ...(run.charSpacing !== undefined && { charSpacing: run.charSpacing }),
                ...(run.caps !== undefined && { caps: run.caps }), ...(run.gradient !== undefined && { gradient: run.gradient }) }, false)
        })
    })
}

/**  build one `a:p` paragraph including paragraph properties; its runs
     take the paragraph's language, else the given one. The paragraph's
     own fields go onto the kept first paragraph's properties (el.set),
     else onto fresh ones.  */
const buildParagraph = (doc: Document, p: Paragraph, lang: string, kept: KeptFormat | null, styleAt: ListStyle): Element => {
    const el = doc.createElementNS(NS_A, "a:p")
    const keptLevel = Number(kept?.pPr?.getAttribute("lvl") ?? "0")
    const style = styleAt(p.level ?? keptLevel)
    const needsPPr = p.level !== undefined || p.alignment !== undefined || p.bullet === false
        || p.bullet === "number" || (p.bullet === true && !style.bullet) || p.lineSpacing !== undefined
        || p.spaceBefore !== undefined || p.spaceAfter !== undefined || p.indent !== undefined || p.firstLine !== undefined
        || p.tabs !== undefined
    const pPr = kept?.pPr !== null && kept?.pPr !== undefined ? doc.importNode(kept.pPr, true) as Element
        : needsPPr ? doc.createElementNS(NS_A, "a:pPr") : null
    if (pPr !== null) {
        /*  a kept indent belongs to the kept level: another level takes
            its list style's own  */
        const relevel = p.level !== undefined && kept?.pPr !== null && kept?.pPr !== undefined && p.level !== keptLevel
        if (relevel) {
            pPr.removeAttribute("marL")
            pPr.removeAttribute("indent")
        }
        if (p.level !== undefined)
            pPr.setAttribute("lvl", String(p.level))

        /*  a kept bullet character gets the hanging indent of the new level  */
        if (relevel && p.bullet === undefined && childrenOf(pPr, [ "a:buChar", "a:buBlip" ]).length > 0)
            applyBullet(doc, pPr, true, style)
        if (p.alignment !== undefined)
            pPr.setAttribute("algn", { left: "l", center: "ctr", right: "r", justify: "just" }[p.alignment])
        if (p.lineSpacing !== undefined)
            place(pPr, spacing(doc, "a:lnSpc", "a:spcPct", p.lineSpacing * 100000), PPR_ORDER, [ "a:lnSpc" ])
        if (p.spaceBefore !== undefined)
            place(pPr, spacing(doc, "a:spcBef", "a:spcPts", p.spaceBefore * 100), PPR_ORDER, [ "a:spcBef" ])
        if (p.spaceAfter !== undefined)
            place(pPr, spacing(doc, "a:spcAft", "a:spcPts", p.spaceAfter * 100), PPR_ORDER, [ "a:spcAft" ])
        if (p.bullet !== undefined)
            applyBullet(doc, pPr, p.bullet, style)
        applyParagraphLayout(pPr, p)
        el.appendChild(pPr)
    }
    const runs = runsOf(p)
    for (const run of runs)
        for (const node of kept === null ? buildRun(doc, run, p.lang ?? lang) : buildRun(doc, run, lang, kept, p.lang))
            el.appendChild(node)
    return el
}

/**
 *  Replace (or append to) the text of a text body (`p:txBody` of a
 *  shape, `a:txBody` of a table cell). A vertical tab in the text is a
 *  line break inside its paragraph (`a:br`). Replaced text drops the
 *  shrink-on-overflow scale PowerPoint computed for the old one
 *  (`a:normAutofit` stays, without `fontScale` and `lnSpcReduction`).
 *
 *  @param txBody - the text body
 *  @param text - validated rich text payload
 *  @param append - keep existing paragraphs and append instead of replacing
 *  @param lang - the language of runs that state none (the deck language)
 *  @param keep - whether the body's first paragraph and run format stays
 *                under the new text, its own fields merged in (el.set)
 *  @param styleBullets - whether the body's list style brings its own
 *                bullets (`true`: at every level), or the inherited list
 *                style of a placeholder by level: where it shows a bullet,
 *                `bullet: true` writes none
 */
export const setBodyText = (txBody: Element, text: RichText, append: boolean, lang: string, keep = false,
    styleBullets: boolean | ListStyle = false): void => {
    const doc = txBody.ownerDocument as Document
    const styleAt: ListStyle = typeof styleBullets === "function" ? styleBullets
        : () => ({ bullet: styleBullets, hanging: false })
    const first = childrenOf(txBody, [ "a:p" ])[0]
    const kept: KeptFormat | null = !keep || first === undefined ? null : {
        pPr: childrenOf(first, [ "a:pPr" ])[0] ?? null,
        rPr: childrenOf(txBody, [ "a:p" ]).flatMap((p) => childrenOf(p, [ "a:r" ]))
            .map((r) => childrenOf(r, [ "a:rPr" ])[0] ?? null)[0] ?? childrenOf(first, [ "a:endParaRPr" ])[0] ?? null
    }
    if (!append) {
        for (const p of childrenOf(txBody, [ "a:p" ]))
            txBody.removeChild(p)
        for (const fit of childrenOf(txBody, [ "a:bodyPr" ]).flatMap((bodyPr) => childrenOf(bodyPr, [ "a:normAutofit" ]))) {
            fit.removeAttribute("fontScale")
            fit.removeAttribute("lnSpcReduction")
        }
    }
    for (const paragraph of toParagraphs(text))
        txBody.appendChild(buildParagraph(doc, paragraph, lang, kept, styleAt))
}

/**
 *  The text body of a shape; a shape (`p:sp`) without one gets one,
 *  after its style.
 *
 *  @param shape - the shape
 *  @param paragraph - whether a new body gets its empty paragraph (a
 *                     body without new text needs one)
 *  @returns the text body, null when the element takes none
 */
export const textBodyOf = (shape: Element, paragraph: boolean): Element | null => {
    let txBody = firstElement(shape, "p:txBody")
    if (txBody === null && shape.nodeName === "p:sp") {
        const doc = shape.ownerDocument as Document
        txBody = doc.createElementNS(shape.namespaceURI, "p:txBody")
        txBody.appendChild(doc.createElementNS(NS_A, "a:bodyPr"))
        txBody.appendChild(doc.createElementNS(NS_A, "a:lstStyle"))
        if (paragraph)
            txBody.appendChild(doc.createElementNS(NS_A, "a:p"))
        let anchor: Node | null = shape.firstChild
        while (anchor !== null && !(anchor.nodeType === 1 && anchor.nodeName === "p:extLst"))
            anchor = anchor.nextSibling
        shape.insertBefore(txBody, anchor)
    }
    return txBody
}

/**  the id of a date field pptc puts in (`a:fld id`): fields are
     PowerPoint's by type, the id only tells one field from another  */
const DATE_FIELD_ID = "{0C7E3A51-2B6D-4F18-9E42-7D5A1C3B8F60}"

/**  the date fields of a scope (`a:fld` of a `datetime` type)  */
export const dateFields = (scope: Element): Element[] =>
    elements(scope, "a:fld").filter((f) => /^datetime\d*$/.test(f.getAttribute("type") ?? ""))

/**
 *  Set the date a shape shows (slide.fill `date`): an updating date in a
 *  format -- its date fields take the format, a shape without one gets
 *  one in place of its text, in the format of its first run --, or a
 *  fixed date: its first date field becomes a run of the text in the
 *  field's format (the other date fields go), a shape without one gets
 *  the text in the kept format.
 *
 *  @param shape - the date placeholder
 *  @param date - the format of an updating date or the fixed text
 *  @param lang - the language of new runs
 */
export const setDateField = (shape: Element, date: DateSetting, lang: string): void => {
    const txBody = textBodyOf(shape, true)
    if (txBody === null)
        return
    const doc = txBody.ownerDocument as Document
    const fields = dateFields(txBody)
    if ("fixed" in date) {
        if (fields.length === 0) {
            setBodyText(txBody, date.fixed, false, lang, true, true)
            return
        }
        const [ first, ...rest ] = fields as [ Element, ...Element[] ]
        const r = doc.createElementNS(NS_A, "a:r")
        const rPr = childrenOf(first, [ "a:rPr" ])[0]
        r.appendChild(rPr !== undefined ? rPr.cloneNode(true) : buildRunProps(doc, {}, lang))
        const t = doc.createElementNS(NS_A, "a:t")
        t.appendChild(doc.createTextNode(date.fixed))
        r.appendChild(t)
        first.parentNode?.replaceChild(r, first)
        for (const field of rest)
            field.parentNode?.removeChild(field)
        return
    }
    if (fields.length > 0) {
        for (const field of fields)
            field.setAttribute("type", date.format)
        return
    }
    const ps = childrenOf(txBody, [ "a:p" ])
    const p = ps[0] ?? txBody.appendChild(doc.createElementNS(NS_A, "a:p")) as Element
    for (const other of ps.slice(1))
        txBody.removeChild(other)
    const kept = childrenOf(p, [ "a:r" ]).map((run) => childrenOf(run, [ "a:rPr" ])[0])[0]
    for (const old of childrenOf(p, [ "a:r", "a:br", "a:fld" ]))
        p.removeChild(old)
    const field = doc.createElementNS(NS_A, "a:fld")
    field.setAttribute("id", DATE_FIELD_ID)
    field.setAttribute("type", date.format)
    field.appendChild(kept !== undefined ? kept.cloneNode(true) : buildRunProps(doc, {}, lang))
    field.appendChild(doc.createElementNS(NS_A, "a:t"))
    p.insertBefore(field, childrenOf(p, [ "a:endParaRPr" ])[0] ?? null)
}

/**
 *  Replace (or append to) the text content of a shape's txBody. A
 *  placeholder keeps the bullets of its list style.
 *
 *  @param shape - the `p:sp` element to write into
 *  @param text - validated rich text payload
 *  @param append - keep existing paragraphs and append instead of replacing
 *  @param lang - the language of runs that state none (the deck language)
 *  @param keep - whether new text keeps the first paragraph and run
 *                format, its own fields merged in (el.set)
 *  @param listStyle - the list style a placeholder inherits
 *                (`placeholderListStyle`); unknown: bullets at every level
 *  @throws PptcError E_ENGINE when the shape takes no text (a picture or
 *          graphic frame) -- the planner rejects that before
 */
export const setShapeText = (shape: Element, text: RichText, append: boolean, lang: string, keep = false,
    listStyle: ListStyle | null = null): void => {
    const txBody = textBodyOf(shape, false)
    if (txBody === null)
        throw new PptcError("E_ENGINE", `shape '${firstElement(shape, "p:cNvPr")?.getAttribute("name") ?? ""}' `
            + `(${shape.nodeName}) has no text body to take text`)
    setBodyText(txBody, text, append, lang, keep, firstElement(shape, "p:ph") === null ? false : listStyle ?? true)
}

/**
 *  Find and replace plain text in a text body, paragraph by paragraph: a
 *  match may span runs (the first touched run takes the replacement and
 *  keeps its format, emptied runs go) but never a field (`a:fld`, e.g. the
 *  slide number) or a line break, whose text stays untouched.
 *
 *  @param txBody - the text body (changed in place)
 *  @param spec - what to replace
 *  @returns the number of replacements and the runs that went (their
 *           links may leave the part)
 */
export const replaceInBody = (txBody: Element, spec: ReplaceSpec): { count: number, dropped: Element[] } => {
    let count = 0
    const dropped: Element[] = []
    for (const p of childrenOf(txBody, [ "a:p" ])) {
        const segments: Element[][] = [ [] ]
        for (let n = p.firstChild; n !== null; n = n.nextSibling)
            if (n.nodeType === 1 && n.nodeName === "a:r")
                (segments[segments.length - 1] as Element[]).push(n as Element)
            else if (n.nodeType === 1)
                segments.push([])
        for (const runs of segments.filter((seg) => seg.length > 0)) {
            const ts = runs.map((r) => childrenOf(r, [ "a:t" ])[0] ?? null)
            const done = replaceRuns(ts.map((t) => t?.textContent ?? ""), spec)
            if (done.count === 0)
                continue
            count += done.count
            runs.forEach((r, i) => {
                const text = done.texts[i]
                const t = ts[i] ?? null
                if (text === null || text === undefined) {
                    p.removeChild(r)
                    dropped.push(r)
                }
                else if (t !== null && text !== t.textContent) {
                    while (t.firstChild !== null)
                        t.removeChild(t.firstChild)
                    t.appendChild((r.ownerDocument as Document).createTextNode(text))
                }
            })
        }
    }
    return { count, dropped }
}

/**  the alignments of a paragraph (`algn`) the text box estimate knows  */
const ALIGNS: Readonly<Record<string, TextLayout["align"]>> = { l: "left", ctr: "center", r: "right" }

/**
 *  How the text of a shape lies in its frame (EMU) as its XML says: its
 *  paragraphs, its largest font size (18 pt when it inherits one), the
 *  body's anchoring and inner margins, the paragraphs' alignment (left
 *  when a paragraph inherits one) -- the text box estimate (`textBox`)
 *  of the engine's lint and of the planner's (`state` keeps the size and
 *  alignment of every such shape).
 *
 *  @param shape - the shape element
 *  @returns the layout, null when the estimate would not hold -- a
 *           placeholder (its text formats inherited), vertical text, text
 *           columns: its whole frame counts
 */
export const textLayoutOf = (shape: Element): TextLayout | null => {
    const body = childrenOf(shape, [ "p:txBody" ])[0]
    const pr = body === undefined ? undefined : childrenOf(body, [ "a:bodyPr" ])[0]
    if (body === undefined || pr === undefined || firstElement(shape, "p:ph") !== null
        || ![ "", "horz" ].includes(pr.getAttribute("vert") ?? "") || Number(pr.getAttribute("numCol") ?? "1") > 1)
        return null
    const paras = childrenOf(body, [ "a:p" ])
    const sizes = [ ...elements(body, "a:rPr"), ...elements(body, "a:endParaRPr") ].map((r) => Number(r.getAttribute("sz") ?? "NaN") / 100)
        .filter((sz) => Number.isFinite(sz) && sz > 0)
    const aligns = new Set(paras.map((para) => childrenOf(para, [ "a:pPr" ])[0]?.getAttribute("algn") ?? "l"))
    const anchor = pr.getAttribute("anchor")
    const inset = (name: string, def: number): number => {
        const v = Number(pr.getAttribute(name) ?? "NaN")
        return Number.isFinite(v) ? v : def
    }
    return {
        lines: paras.map(paragraphText),
        sizePt: sizes.length === 0 ? 18 : Math.max(...sizes),
        anchor: anchor === "ctr" ? "middle" : anchor === "b" ? "bottom" : "top",
        align: aligns.size === 1 ? ALIGNS[[ ...aligns ][0] as string] ?? null : null,
        inset: [ inset("lIns", 91440), inset("tIns", 45720), inset("rIns", 91440), inset("bIns", 45720) ]
    }
}
