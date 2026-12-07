/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/reader: read-only OOXML access. Opens .pptx/.potx archives and
**  extracts the domain read models: TemplateInfo (layouts, theme, capacity)
**  and DeckState (slides, shapes, rev token). This module never writes.
*/

import JSZip from "jszip"
import { readFileSync } from "node:fs"
import path from "node:path"
import type { Document, Element } from "@xmldom/xmldom"
import { PptcError } from "../infra/errors.js"
import { contentHash, requireFile } from "../infra/fs.js"
import { estimateCapacity } from "../core/describe/capacity.js"
import { regionWithin, coverageFraction } from "../core/describe/position.js"
import { childOf, elements, firstElement, drawingText, parseXml } from "./xml.js"
import { normalizeRelTargets, optText, relMap, relTargets, relsPartOf, slideList } from "./parts.js"
import { ThemeResolver, modifiedColor, schemeColors } from "./theme.js"
import { readChart } from "./chart.js"
import { childChain, shapeChildren, slideBoxOf, xfrmOf } from "./xfrm.js"
import { routeOf, sideOfSite, type Chain } from "../core/geometry.js"
import { emuToInch, isFooterKind } from "../core/model.js"
import { tableStyleName, type DeckTableStyle } from "../core/table-styles.js"
import { slideAnimations } from "./anim-state.js"
import { readTransition } from "./transition.js"
import { commentAuthors, readComments } from "./comments.js"
import { smartArtLayout, smartArtNodes } from "./smartart.js"
import { readBackground } from "./background.js"
import { radiusOf, readEffects, readGradient } from "./effects.js"
import { focusOf } from "./image-size.js"
import { textLayoutOf } from "./text.js"
import type {
    BandSlot, ChartInfo, CommentInfo, DeckSection, DeckState, Frame, Layout, ParaInfo, Placeholder, PlaceholderKind, PlaceholderSlot,
    RunInfo, ShapeInfo, SlideInfo, SlideSlot, TemplateInfo, TextDirectionInfo, TextFacts
} from "../core/model.js"

/**  An opened OOXML archive with cached XML parsing.  */
export class DeckArchive {
    private readonly cache = new Map<string, Document>()
    private resolver: ThemeResolver | null = null

    private constructor(
        /**  underlying zip archive  */
        readonly zip: JSZip,
        /**  absolute source file path  */
        readonly file: string,
        /**  whether absolute rel targets were rewritten in memory (the file
             on disk then differs from `zip`)  */
        readonly normalized: boolean,
        /**  the file's bytes as read (what an apply edits)  */
        readonly bytes: Buffer
    ) {}

    /**
     *  Open a .pptx or .potx file.
     *
     *  @param file - path of the archive
     *  @returns the opened archive
     *  @throws PptcError E_FILE when missing or not a zip
     */
    static async open(file: string): Promise<DeckArchive> {
        requireFile(file, "presentation file")
        try {
            const bytes = readFileSync(file)
            const zip = await JSZip.loadAsync(bytes)
            const normalized = await normalizeRelTargets(zip)
            return new DeckArchive(zip, path.resolve(file), normalized, bytes)
        }
        catch {
            throw new PptcError("E_FILE", `'${file}' is not a readable pptx/potx archive`)
        }
    }

    /**
     *  Raw string content of an archive part.
     *
     *  @param part - part path inside the archive
     *  @returns content, or null when the part does not exist
     */
    async text(part: string): Promise<string | null> {
        return await optText(this.zip, part)
    }

    /**
     *  Parsed XML of an archive part (cached).
     *
     *  @param part - part path inside the archive
     *  @returns DOM document
     *  @throws PptcError E_TEMPLATE when the part is missing
     */
    async xml(part: string): Promise<Document> {
        const cached = this.cache.get(part)
        if (cached !== undefined)
            return cached
        const text = await this.text(part)
        if (text === null)
            throw new PptcError("E_TEMPLATE", `archive part missing: ${part}`)
        let doc: Document
        try {
            doc = parseXml(text)
        }
        catch (err) {
            throw new PptcError("E_FILE", `part ${part} is not well-formed XML: ${String(err).slice(0, 120)}`)
        }
        this.cache.set(part, doc)
        return doc
    }

    /**
     *  The theme resolver of the archive, shared by all its readers; it
     *  parses through the archive's DOM cache.
     *
     *  @returns the resolver
     */
    get themes(): ThemeResolver {
        this.resolver ??= new ThemeResolver(this.zip, async (part) => await this.xml(part))
        return this.resolver
    }
}

/**  normalize an OOXML placeholder `type` attribute to a PlaceholderKind  */
const phKind = (type: string | null): PlaceholderKind => {
    switch (type) {
        case "title":
        case "ctrTitle": return "title"
        case "subTitle": return "subtitle"
        case "pic": return "picture"
        case "ftr": return "footer"
        case "sldNum": return "slideNumber"
        case "dt": return "date"
        case null:
        case "body": return "body"
        default: return "other"
    }
}

/**  extract the frame of a shape from its `a:xfrm` (autoshapes/placeholders)
     or `p:xfrm` (graphicFrame: tables, charts), null when inherited  */
const shapeFrame = (sp: Element): Frame | null => {
    const xfrm = firstElement(sp, "a:xfrm") ?? firstElement(sp, "p:xfrm")
    if (xfrm === null)
        return null
    const off = firstElement(xfrm, "a:off")
    const ext = firstElement(xfrm, "a:ext")
    if (off === null || ext === null)
        return null
    return {
        x: emuToInch(Number(off.getAttribute("x"))),
        y: emuToInch(Number(off.getAttribute("y"))),
        w: emuToInch(Number(ext.getAttribute("cx"))),
        h: emuToInch(Number(ext.getAttribute("cy")))
    }
}

/**  read `p:ph` facts of a shape, null when the shape is no placeholder  */
const phFacts = (sp: Element): { idx: number, kind: PlaceholderKind } | null => {
    const ph = firstElement(sp, "p:ph")
    if (ph === null)
        return null
    return {
        idx: Number(ph.getAttribute("idx") ?? "0"),
        kind: phKind(ph.getAttribute("type"))
    }
}

/**  resolve the layout part paths of all masters, in master order  */
const layoutPartsInOrder = async (archive: DeckArchive): Promise<{ part: string, master: string }[]> => {
    const presRels = await archive.xml("ppt/_rels/presentation.xml.rels")
    const pres = await archive.xml("ppt/presentation.xml")
    const relTarget = (rels: Document, rid: string): string | null => {
        for (const rel of elements(rels, "Relationship"))
            if (rel.getAttribute("Id") === rid)
                return rel.getAttribute("Target")
        return null
    }
    const parts: { part: string, master: string }[] = []
    for (const masterId of elements(pres, "p:sldMasterId")) {
        const target = relTarget(presRels, masterId.getAttribute("r:id") ?? "")
        if (target === null)
            continue
        const masterPart = path.posix.join("ppt", target)
        const master = await archive.xml(masterPart)
        const masterRels = await archive.xml(
            path.posix.join(path.posix.dirname(masterPart), "_rels", `${path.posix.basename(masterPart)}.rels`))
        for (const layoutId of elements(master, "p:sldLayoutId")) {
            const lt = relTarget(masterRels, layoutId.getAttribute("r:id") ?? "")
            if (lt !== null)
                parts.push({
                    part: path.posix.normalize(path.posix.join("ppt/slideMasters", lt)),
                    master: masterPart
                })
        }
    }
    return parts
}

/**  placeholder frames of a master, keyed by "kind:idx" and "kind"  */
const masterFrameMap = async (archive: DeckArchive, masterPart: string): Promise<Map<string, Frame>> => {
    const map = new Map<string, Frame>()
    const master = await archive.xml(masterPart)
    for (const sp of elements(master, "p:sp")) {
        const ph = phFacts(sp)
        const frame = ph === null ? null : shapeFrame(sp)
        if (ph === null || frame === null)
            continue
        map.set(`${ph.kind}:${ph.idx}`, frame)
        if (!map.has(ph.kind))
            map.set(ph.kind, frame)
    }
    return map
}

/**  read default font sizes (pt) for title and body from the master text styles  */
const masterFontSizes = async (archive: DeckArchive): Promise<{ title: number, body: number }> => {
    const fallback = { title: 36, body: 18 }
    try {
        const master = await archive.xml("ppt/slideMasters/slideMaster1.xml")
        const styleSize = (styleTag: string): number | null => {
            const style = firstElement(master, styleTag)
            if (style === null)
                return null
            const lvl1 = firstElement(style, "a:lvl1pPr")
            const rPr = lvl1 === null ? null : firstElement(lvl1, "a:defRPr")
            const sz = rPr?.getAttribute("sz")
            return sz == null ? null : Number(sz) / 100
        }
        return {
            title: styleSize("p:titleStyle") ?? fallback.title,
            body: styleSize("p:bodyStyle") ?? fallback.body
        }
    }
    catch {
        return fallback
    }
}

/**  the first-level font size in pt a layout placeholder sets for its
     text (`a:lstStyle/a:lvl1pPr/a:defRPr@sz`), null when it inherits the
     master's  */
const ownFontSize = (sp: Element): number | null => {
    const txBody = firstElement(sp, "p:txBody")
    const lstStyle = txBody === null ? null : firstElement(txBody, "a:lstStyle")
    const lvl1 = lstStyle === null ? null : firstElement(lstStyle, "a:lvl1pPr")
    const sz = Number((lvl1 === null ? null : firstElement(lvl1, "a:defRPr"))?.getAttribute("sz") ?? "")
    return Number.isFinite(sz) && sz > 0 ? sz / 100 : null
}

/**  read the slide dimensions from presentation.xml (EMU to inch)  */
const readSlideSize = async (archive: DeckArchive): Promise<{ w: number, h: number }> => {
    const pres = await archive.xml("ppt/presentation.xml")
    const sldSz = firstElement(pres, "p:sldSz")
    return {
        w: emuToInch(Number(sldSz?.getAttribute("cx") ?? "12192000")),
        h: emuToInch(Number(sldSz?.getAttribute("cy") ?? "6858000"))
    }
}

/**  read theme fonts (major/minor) and the color scheme from the theme of
     the first slide master (the first theme part of the archive only when
     that does not resolve: it may belong to the notes or handout master)  */
const readTheme = async (
    archive: DeckArchive, themes: ThemeResolver
): Promise<{ fonts: { major: string, minor: string }, colors: Record<string, string> }> => {
    const themePart = await themes.templateTheme() ?? Object.keys(archive.zip.files)
        .find((f) => /^ppt\/theme\/theme\d+\.xml$/.test(f)) ?? "ppt/theme/theme1.xml"
    const theme = await archive.xml(themePart)
    const fontOf = (tag: string): string =>
        firstElement(firstElement(theme, tag) ?? theme, "a:latin")?.getAttribute("typeface") ?? "Calibri"
    return { fonts: { major: fontOf("a:majorFont"), minor: fontOf("a:minorFont") }, colors: schemeColors(theme) }
}

/**  read all layouts with resolved placeholder geometry, capacity and
     picture-overlay coverage; geometry is inherited from the master when a
     layout placeholder carries no own xfrm  */
const readLayouts = async (archive: DeckArchive): Promise<Layout[]> => {
    const sizes = await masterFontSizes(archive)
    const layouts: Layout[] = []
    const parts = await layoutPartsInOrder(archive)
    const masterFrames = new Map<string, Map<string, Frame>>()
    for (let index = 0; index < parts.length; index++) {
        const { part, master } = parts[index] as { part: string, master: string }
        if (!masterFrames.has(master))
            masterFrames.set(master, await masterFrameMap(archive, master))
        const inherited = masterFrames.get(master) as Map<string, Frame>
        const resolveFrame = (sp: Element, kind: PlaceholderKind, idx: number): Frame | null =>
            shapeFrame(sp) ?? inherited.get(`${kind}:${idx}`) ?? inherited.get(kind) ?? null
        const doc = await archive.xml(part)
        const name = firstElement(doc, "p:cSld")?.getAttribute("name") ?? `Layout ${index}`
        const placeholders: Placeholder[] = []
        const reserved: Frame[] = []
        for (const sp of elements(doc, "p:sp")) {
            const ph = phFacts(sp)
            if (ph === null)
                continue
            if (isFooterKind(ph.kind)) {
                const f = resolveFrame(sp, ph.kind, ph.idx)
                if (f !== null)
                    reserved.push(f)
                continue
            }
            const frame = resolveFrame(sp, ph.kind, ph.idx)
            const fontSize = ownFontSize(sp) ?? (ph.kind === "title" ? sizes.title : sizes.body)
            /*  text rotated by 90 or 270 degrees runs along the height  */
            const vert = firstElement(sp, "a:bodyPr")?.getAttribute("vert") ?? ""
            const textFrame = frame !== null && (vert === "vert" || vert === "vert270")
                ? { ...frame, w: frame.h, h: frame.w } : frame
            placeholders.push({
                idx: ph.idx,
                kind: ph.kind,
                name: firstElement(sp, "p:cNvPr")?.getAttribute("name") ?? `Placeholder ${ph.idx}`,
                frame,
                capacity: textFrame !== null && ph.kind !== "picture"
                    ? estimateCapacity(textFrame, fontSize)
                    : null
            })
        }
        /*  picture placeholders: record which text shapes sit on top
            (title over a fullscreen background, footer over the image
            edge, ...) so image prompts keep those regions calm  */
        for (const pic of placeholders) {
            if (pic.kind !== "picture" || pic.frame === null)
                continue
            const overlays: { name: string, region: string }[] = []
            const covering: Frame[] = []
            for (const other of placeholders) {
                if (other === pic || other.kind === "picture" || other.frame === null)
                    continue
                const region = regionWithin(pic.frame, other.frame)
                if (region !== null) {
                    overlays.push({ name: other.name, region })
                    covering.push(other.frame)
                }
            }
            for (const f of reserved) {
                const region = regionWithin(pic.frame, f)
                if (region !== null) {
                    overlays.push({ name: "footer/slide-number", region })
                    covering.push(f)
                }
            }
            if (overlays.length > 0) {
                pic.overlays = overlays
                pic.coverage = coverageFraction(pic.frame, covering)
            }
        }
        layouts.push({ index, name, placeholders, reserved })
    }
    return layouts
}

/**  read PowerPoint p15 drawing guides from the masters, in the order of
     the presentation's master list -- a deck with several masters lints
     against the guides of all of them: `pos` is in 1/8 pt (inch =
     pos/576); orient="horz" is a horizontal line at a Y coordinate,
     otherwise a vertical line at an X coordinate  */
const readGuides = async (archive: DeckArchive): Promise<{ horizontal: number[], vertical: number[] }> => {
    const guides = { horizontal: [] as number[], vertical: [] as number[] }
    const pres = await archive.xml("ppt/presentation.xml")
    const rels = relTargets("ppt/presentation.xml", await archive.xml("ppt/_rels/presentation.xml.rels"))
    for (const id of elements(pres, "p:sldMasterId")) {
        const part = rels.find((r) => r.id === (id.getAttribute("r:id") ?? ""))?.target ?? null
        if (part === null || await archive.text(part) === null)
            continue
        for (const g of elements(await archive.xml(part), "p15:guide")) {
            const pos = Number(g.getAttribute("pos"))
            if (!Number.isFinite(pos))
                continue
            if (g.getAttribute("orient") === "horz")
                guides.horizontal.push(pos / 576)
            else
                guides.vertical.push(pos / 576)
        }
    }
    const uniqSort = (xs: number[]): number[] =>
        Array.from(new Set(xs.map((v) => Math.round(v * 100) / 100))).sort((a, b) => a - b)
    return { horizontal: uniqSort(guides.horizontal), vertical: uniqSort(guides.vertical) }
}

/**  derive the content area: the largest body placeholder with its edges
     snapped to the nearest guides -- the clean target for `el.add` on
     title-only layouts. Undefined when the template has no body placeholder  */
const deriveContentArea = (
    layouts: Layout[],
    guides: { horizontal: number[], vertical: number[] }
): Frame | undefined => {
    const bodies = layouts
        .flatMap((l) => l.placeholders)
        .filter((p) => p.kind === "body" && p.frame !== null)
        .map((p) => p.frame as Frame)
    if (bodies.length === 0)
        return undefined
    const biggest = bodies.reduce((a, b) => (a.w * a.h >= b.w * b.h ? a : b))
    const snap = (v: number, cand: number[]): number => {
        let best = v
        let bestD = 0.4
        for (const c of cand) {
            const d = Math.abs(c - v)
            if (d < bestD) {
                bestD = d
                best = c
            }
        }
        return best
    }
    const x1 = snap(biggest.x, guides.vertical)
    const x2 = snap(biggest.x + biggest.w, guides.vertical)
    const y1 = snap(biggest.y, guides.horizontal)
    const y2 = snap(biggest.y + biggest.h, guides.horizontal)
    return { x: x1, y: y1, w: Math.max(0, x2 - x1), h: Math.max(0, y2 - y1) }
}

/**
 *  Read template-wide data: slide size, theme, and all layouts with resolved
 *  placeholder geometry and capacity. Works on .potx and .pptx alike.
 *
 *  @param archive - opened archive
 *  @param themes - the theme resolver of the archive (shared with the
 *                  slides' theme colors)
 *  @returns the resolved template info
 */
export const readTemplateInfo = async (archive: DeckArchive,
    themes = archive.themes): Promise<TemplateInfo> => {
    const slideSize = await readSlideSize(archive)
    const { fonts, colors } = await readTheme(archive, themes)
    const layouts = await readLayouts(archive)
    const guides = await readGuides(archive)
    const hasGuides = guides.horizontal.length + guides.vertical.length > 0
    const contentArea = deriveContentArea(layouts, guides)
    return {
        slideSize,
        fonts,
        colors,
        layouts,
        ...(hasGuides ? { guides } : {}),
        ...(contentArea !== undefined ? { contentArea } : {})
    }
}

/**  classify a non-placeholder shape element  */
const shapeType = (el: Element): ShapeInfo["type"] => {
    switch (el.nodeName) {
        case "p:pic": return "picture"
        case "p:cxnSp": return "connector"
        case "p:grpSp": return "group"
        case "p:graphicFrame": {
            const uri = firstElement(el, "a:graphicData")?.getAttribute("uri") ?? ""
            return uri.endsWith("/table") ? "table" : uri.endsWith("/chart") ? "chart" : "other"
        }
        default: return "other"
    }
}

/**  the OOXML type and idx of a placeholder's `p:ph`  */
const slotOf = (ph: Element): PlaceholderSlot =>
    ({ type: ph.getAttribute("type") ?? "obj", idx: Number(ph.getAttribute("idx") ?? "0") })

/**  a top-level shape as a layout change sees it, null when it is no
     placeholder  */
const slideSlot = (node: Element, name: string, text: string | null): SlideSlot | null => {
    const ph = node.nodeName === "p:grpSp" || node.nodeName === "p:cxnSp" ? null : firstElement(node, "p:ph")
    if (ph === null)
        return null
    let content: SlideSlot["content"] = null
    if (node.nodeName === "p:pic")
        content = "picture"
    else if (node.nodeName === "p:graphicFrame") {
        const type = shapeType(node)
        content = type === "table" || type === "chart" ? type : "graphic"
    }
    else if ((text ?? "").trim() !== "")
        content = "text"
    else if (firstElement(firstElement(node, "p:spPr") ?? node, "a:blipFill") !== null)
        content = "picture"
    return { ...slotOf(ph), name, content }
}

/**  every placeholder of each layout, footer band included, and the
     footer-band placeholders with their shape name and frame, by layout
     index  */
const readLayoutSlots = async (archive: DeckArchive): Promise<{ slots: PlaceholderSlot[][], bands: BandSlot[][] }> => {
    const slots: PlaceholderSlot[][] = []
    const bands: BandSlot[][] = []
    const masterFrames = new Map<string, Map<string, Frame>>()
    for (const { part, master } of await layoutPartsInOrder(archive)) {
        const shapes = elements(await archive.xml(part), "p:sp")
        slots.push(shapes.flatMap((sp) => {
            const ph = firstElement(sp, "p:ph")
            return ph === null ? [] : [ slotOf(ph) ]
        }))
        const band: BandSlot[] = []
        for (const sp of shapes) {
            const type = firstElement(sp, "p:ph")?.getAttribute("type") ?? ""
            const ph = phFacts(sp)
            if (ph === null || (type !== "ftr" && type !== "sldNum" && type !== "dt"))
                continue
            if (!masterFrames.has(master))
                masterFrames.set(master, await masterFrameMap(archive, master))
            const inherited = masterFrames.get(master) as Map<string, Frame>
            band.push({ type, name: firstElement(sp, "p:cNvPr")?.getAttribute("name") ?? "",
                frame: shapeFrame(sp) ?? inherited.get(`${ph.kind}:${ph.idx}`) ?? inherited.get(ph.kind) ?? null })
        }
        bands.push(band)
    }
    return { slots, bands }
}

/**  the data of a chart part, null when it is missing or unreadable  */
const chartData = async (archive: DeckArchive, part: string | null): Promise<ChartInfo | null> => {
    const text = part === null ? null : await archive.text(part)
    if (text === null)
        return null
    try {
        return readChart(parseXml(text))
    }
    catch {
        return null
    }
}

/**  extract table cell texts from a graphicFrame  */
const tableCells = (frame: Element): string[][] =>
    elements(frame, "a:tr").map((tr) => elements(tr, "a:tc").map((tc) => drawingText(tc)))

/**  the text direction of an OOXML `vert` value, undefined when horizontal
     (or a direction el.add does not write)  */
const textDirectionOf = (vert: string | null | undefined): TextDirectionInfo | undefined =>
    ({ vert: "rotate90", vert270: "rotate270", wordArtVert: "stacked" } as Record<string, TextDirectionInfo>)[vert ?? ""]

/**  the table style options of `a:tblPr`, in el.add's order  */
const BANDING = [ "firstRow", "lastRow", "firstCol", "lastCol", "bandRow", "bandCol" ] as const

/**  whether an OOXML boolean attribute is on  */
const on = (value: string | null | undefined): boolean => value === "1" || value === "true" || value === "on"

/**  the merged cells, the cells with vertical text and those with a fill
     of their own of a table, by grid position (`gridSpan`/`rowSpan` on
     the top-left cell, `tcPr@vert`, a `tcPr` solid fill), its style and
     style options  */
const tableLayout = (frame: Element, colors: Record<string, string>, styles: DeckTableStyle[]):
    Pick<ShapeInfo, "merges" | "cellTextDirections" | "headerRow" | "style" | "banding" | "cellFills"> => {
    const merges: NonNullable<ShapeInfo["merges"]> = []
    const directions: NonNullable<ShapeInfo["cellTextDirections"]> = []
    const fills: NonNullable<ShapeInfo["cellFills"]> = []
    elements(frame, "a:tr").forEach((tr, row) => {
        elements(tr, "a:tc").filter((tc) => tc.parentNode === tr).forEach((tc, col) => {
            const colspan = Number(tc.getAttribute("gridSpan") ?? "1") || 1
            const rowspan = Number(tc.getAttribute("rowSpan") ?? "1") || 1
            if (colspan > 1 || rowspan > 1)
                merges.push({ row, col, rowspan, colspan })
            const tcPr = childOf(tc, ["a:tcPr"])
            const textDirection = textDirectionOf(tcPr?.getAttribute("vert"))
            if (textDirection !== undefined)
                directions.push({ row, col, textDirection })
            const solid = on(tc.getAttribute("hMerge")) || on(tc.getAttribute("vMerge")) ? null : childOf(tcPr, ["a:solidFill"])
            const fill = colorOf(solid, colors)
            if (fill !== undefined) {
                const alpha = Number(solid === null ? NaN : firstElement(solid, "a:alpha")?.getAttribute("val") ?? NaN)
                fills.push({ row, col, fill, ...(Number.isFinite(alpha) && alpha < 100000
                    && { transparency: Math.round((100000 - alpha) / 10) / 100 }) })
            }
        })
    })
    const tblPr = firstElement(frame, "a:tblPr")
    const styleId = firstElement(tblPr ?? frame, "a:tableStyleId")?.textContent?.trim() ?? ""
    const banding = Object.fromEntries(BANDING.filter((flag) => on(tblPr?.getAttribute(flag))).map((flag) => [ flag, true ]))
    return {
        ...(merges.length > 0 && { merges }),
        ...(directions.length > 0 && { cellTextDirections: directions }),
        ...(banding.firstRow === true && { headerRow: true }),
        ...(styleId !== "" && { style: tableStyleName(styleId, styles) }),
        ...(Object.keys(banding).length > 0 && { banding }),
        ...(fills.length > 0 && { cellFills: fills })
    }
}

/**
 *  The table styles a deck defines (its `ppt/tableStyles.xml`, found
 *  through the presentation's relationships) and its default style.
 *
 *  @param archive - the deck archive
 *  @param rels - the presentation's relationships
 *  @returns the styles (GUID, name) and the default style's GUID
 */
const readTableStyles = async (archive: DeckArchive, rels: ReturnType<typeof relTargets>):
    Promise<{ styles: DeckTableStyle[], def: string | null }> => {
    const part = rels.find((r) => r.kind === "tableStyles")?.target ?? null
    const text = part === null ? null : await archive.text(part)
    if (text === null)
        return { styles: [], def: null }
    try {
        const doc = parseXml(text)
        const styles = elements(doc, "a:tblStyle").flatMap((st) => {
            const id = st.getAttribute("styleId") ?? ""
            return id === "" ? [] : [ { id, name: st.getAttribute("styleName") ?? id } ]
        })
        const def = doc.documentElement?.getAttribute("def") ?? ""
        return { styles, def: def === "" ? null : def }
    }
    catch {
        return { styles: [], def: null }
    }
}

/**  OOXML line end types and their el.add arrow names  */
const ARROW_OF: Record<string, string> = {
    arrow: "arrow", triangle: "triangle", stealth: "stealth", diamond: "diamond", oval: "oval"
}

/**  the line end decorations of a shape's outline  */
const lineEnds = (node: Element): Pick<ShapeInfo, "startArrow" | "endArrow"> => {
    const ln = childOf(firstElement(node, "p:spPr"), ["a:ln"])
    if (ln === null)
        return {}
    const head = ARROW_OF[childOf(ln, ["a:headEnd"])?.getAttribute("type") ?? ""]
    const tail = ARROW_OF[childOf(ln, ["a:tailEnd"])?.getAttribute("type") ?? ""]
    return {
        ...(head !== undefined && { startArrow: head }),
        ...(tail !== undefined && { endArrow: tail })
    }
}

/**  resolve a DrawingML color container (a:solidFill, a:ln, ...) to an RRGGBB
     hex; `a:schemeClr` references are resolved against the slide's theme
     colors (`ThemeResolver.palette`), a theme color variant's modifiers
     (lighter, darker) applied  */
const colorOf = (el: Element | null, colors: Record<string, string>): string | undefined => {
    if (el === null)
        return undefined
    const srgb = firstElement(el, "a:srgbClr")
    const val = srgb?.getAttribute("val")
    if (srgb !== null && val !== null && val !== undefined)
        return modifiedColor(val, srgb)
    const scheme = firstElement(el, "a:schemeClr")
    const base = colors[scheme?.getAttribute("val") ?? ""]
    return scheme === null || base === undefined ? undefined : modifiedColor(base, scheme)
}

/**  the outline of shape properties: its colour (solid or a gradient)
     and width  */
const outlineOf = (spPr: Element | null, colors: Record<string, string>): Pick<ShapeInfo, "border" | "borderPt"> => {
    const out: Pick<ShapeInfo, "border" | "borderPt"> = {}
    const ln = childOf(spPr, ["a:ln"])
    const border = colorOf(childOf(ln, ["a:solidFill"]), colors)
    if (border !== undefined)
        out.border = border
    const gradient = childOf(ln, ["a:gradFill"])
    if (gradient !== null)
        out.border = { gradient: readGradient(gradient, (el) => colorOf(el, colors)) }
    const lnW = ln?.getAttribute("w")
    if (lnW !== null && lnW !== undefined && lnW !== "")
        out.borderPt = Math.round((Number(lnW) / 12700) * 100) / 100
    return out
}

/**  autoshape style of a `p:sp` (preset, fill, border, first-run font),
     theme colors resolved -- the read mirror of el.add's shape vocabulary  */
const shapeStyle = (sp: Element, colors: Record<string, string>): Partial<ShapeInfo> => {
    const out: Partial<ShapeInfo> = {}
    const spPr = firstElement(sp, "p:spPr")
    const prst = firstElement(sp, "a:prstGeom")?.getAttribute("prst")
    if (prst !== null && prst !== undefined)
        out.shape = prst
    const solid = childOf(spPr, ["a:solidFill"])
    const fill = colorOf(solid, colors)
    if (fill !== undefined)
        out.fill = fill
    const gradient = childOf(spPr, ["a:gradFill"])
    if (gradient !== null)
        out.fill = { gradient: readGradient(gradient, (el) => colorOf(el, colors)) }
    const alpha = Number(solid === null ? NaN : firstElement(solid, "a:alpha")?.getAttribute("val") ?? NaN)
    if (Number.isFinite(alpha) && alpha < 100000)
        out.transparency = Math.round((100000 - alpha) / 10) / 100
    Object.assign(out, outlineOf(spPr, colors))
    const ext = childOf(childOf(spPr, ["a:xfrm"]), ["a:ext"])
    const radius = ext === null ? null
        : radiusOf(spPr, Math.min(Number(ext.getAttribute("cx") ?? "0"), Number(ext.getAttribute("cy") ?? "0")))
    if (radius !== null)
        out.radius = radius
    const rPr = firstElement(sp, "a:rPr")
    const sz = rPr?.getAttribute("sz")
    if (sz !== null && sz !== undefined)
        out.fontSize = Number(sz) / 100
    const fontColor = colorOf(childOf(rPr, ["a:solidFill"]), colors)
    if (fontColor !== undefined)
        out.fontColor = fontColor
    const face = rPr === null ? null : firstElement(rPr, "a:latin")?.getAttribute("typeface")
    if (face !== null && face !== undefined)
        out.fontFace = face
    return out
}

/**  the frame of a group's child on the slide (its groups' transforms
     applied), null when it has no transform of its own  */
const childFrame = (node: Element, chain: Chain): Frame | null => {
    const box = slideBoxOf(node, chain)
    return box === null ? null : { x: emuToInch(box.x), y: emuToInch(box.y), w: emuToInch(box.w), h: emuToInch(box.h) }
}

/**  the preset geometry of a shape, picture or connector, null when it
     has none of its own  */
const presetOf = (node: Element): string | null =>
    childOf(childOf(node, ["p:spPr"]), ["a:prstGeom"])?.getAttribute("prst") ?? null

/**  OOXML preset dashes and their el.add names where they differ  */
const DASH_OF: Record<string, string> = { lgDash: "longDash", lgDashDot: "longDashDot", lgDashDotDot: "longDashDotDot" }

/**  the dash style of a shape's outline when it is not solid  */
const dashOf = (node: Element): Pick<ShapeInfo, "dash"> => {
    const val = childOf(childOf(childOf(node, ["p:spPr"]), ["a:ln"]), ["a:prstDash"])?.getAttribute("val") ?? ""
    return val === "" || val === "solid" ? {} : { dash: DASH_OF[val] ?? val }
}

/**  rotation, alt text and title of a shape (cNvPr, its transform); a
     group's child turns with its groups  */
const description = (node: Element, chain: Chain = []): Pick<ShapeInfo, "rotation" | "altText" | "title"> => {
    const cNvPr = firstElement(node, "p:cNvPr")
    const descr = cNvPr?.getAttribute("descr") ?? ""
    const title = cNvPr?.getAttribute("title") ?? ""
    const rot = Number((firstElement(node, "a:xfrm") ?? firstElement(node, "p:xfrm"))?.getAttribute("rot") ?? "0")
    /*  through the groups from the inside out: a mirrored group turns
        what lies in it the other way  */
    const turned = chain.reduceRight((sum, g) => (g.flipH !== g.flipV ? -sum : sum) + g.rot, Number.isFinite(rot) ? rot / 60000 : 0)
    const rotation = chain.length === 0 ? (Number.isFinite(rot) ? Math.round(rot / 600) / 100 : 0)
        : Math.round((((turned % 360) + 360) % 360) * 100) / 100
    return {
        ...(rotation !== 0 && { rotation }),
        ...(descr !== "" && { altText: descr }),
        ...(title !== "" && { title })
    }
}

/**  the anchoring, inner margin and columns a text body sets (`a:bodyPr`)  */
const bodyLayout = (bodyPr: Element | null): Pick<ShapeInfo, "valign" | "margin" | "columns" | "columnGap"> => {
    if (bodyPr === null)
        return {}
    const valign = ({ t: "top", ctr: "middle", b: "bottom" } as const)[bodyPr.getAttribute("anchor") as "t" | "ctr" | "b"]
    const sides = [ [ "lIns", 91440 ], [ "tIns", 45720 ], [ "rIns", 91440 ], [ "bIns", 45720 ] ] as const
    const set = sides.some(([ attr ]) => (bodyPr.getAttribute(attr) ?? "") !== "")
    const margin = sides.map(([ attr, def ]) => {
        const v = Number(bodyPr.getAttribute(attr) ?? "")
        return emuToInch((bodyPr.getAttribute(attr) ?? "") !== "" && Number.isFinite(v) ? v : def)
    }) as [ number, number, number, number ]
    const columns = Number(bodyPr.getAttribute("numCol") ?? "1")
    const columnGap = lengthOf(bodyPr, "spcCol")
    return {
        ...(valign !== undefined && { valign }),
        ...(set && { margin: margin.every((m) => m === margin[0]) ? margin[0] : margin }),
        ...(Number.isInteger(columns) && columns > 1 && { columns }),
        ...(columnGap !== undefined && { columnGap })
    }
}

/**  the click target of an `a:hlinkClick` as a write input takes it: the
     URL of an external link, `slide:id:N` for a jump to a slide of the
     deck; undefined for other actions (next slide, custom show, ...)  */
type LinkOf = (hlink: Element | null) => string | undefined

/**  read one `a:r` run into the RunInfo shape (mirrors a slide.fill run)  */
const runStyle = (r: Element, colors: Record<string, string>, linkOf: LinkOf): RunInfo => {
    const out: RunInfo = { text: firstElement(r, "a:t")?.textContent ?? "" }
    const rPr = firstElement(r, "a:rPr")
    if (rPr === null)
        return out
    const hyperlink = linkOf(childOf(rPr, ["a:hlinkClick"]))
    if (hyperlink !== undefined)
        out.hyperlink = hyperlink
    const face = firstElement(rPr, "a:latin")?.getAttribute("typeface")
    if (face !== null && face !== undefined && face !== "")
        out.font = face
    const sz = rPr.getAttribute("sz")
    if (sz !== null && sz !== "")
        out.size = Number(sz) / 100
    if (rPr.getAttribute("b") === "1")
        out.bold = true
    if (rPr.getAttribute("i") === "1")
        out.italic = true
    const u = rPr.getAttribute("u")
    if (u !== null && u !== "" && u !== "none")
        out.underline = true
    const strike = rPr.getAttribute("strike")
    if (strike !== null && strike !== "" && strike !== "noStrike")
        out.strike = true
    const baseline = Number(rPr.getAttribute("baseline") ?? "0")
    if (baseline > 0)
        out.superscript = true
    else if (baseline < 0)
        out.subscript = true
    const color = colorOf(childOf(rPr, ["a:solidFill"]), colors)
    if (color !== undefined)
        out.color = color
    const gradient = childOf(rPr, ["a:gradFill"])
    if (gradient !== null)
        out.gradient = readGradient(gradient, (el) => colorOf(el, colors))
    const highlight = colorOf(childOf(rPr, ["a:highlight"]), colors)
    if (highlight !== undefined)
        out.highlight = highlight
    const spc = Number(rPr.getAttribute("spc") ?? "0")
    if (Number.isFinite(spc) && spc !== 0)
        out.charSpacing = spc / 100
    const cap = rPr.getAttribute("cap")
    if (cap === "all" || cap === "small")
        out.caps = cap
    return out
}

/**  the runs of a paragraph; a line break (`a:br`) reads as a vertical
     tab at the end of the run before it (the start of the first run)  */
const paragraphRuns = (p: Element, colors: Record<string, string>, linkOf: LinkOf, lang?: string): RunInfo[] => {
    const runs: RunInfo[] = []
    let pending = ""
    const walk = (el: Element): void => {
        for (let n = el.firstChild; n !== null; n = n.nextSibling)
            if (n.nodeType !== 1)
                continue
            else if (n.nodeName === "a:r") {
                const run = runStyle(n as Element, colors, linkOf)
                run.text = pending + run.text
                /*  a language other than the element's (its first run's)  */
                const own = childOf(n as Element, ["a:rPr"])?.getAttribute("lang") ?? ""
                if (own !== "" && lang !== undefined && own !== lang)
                    run.lang = own
                pending = ""
                runs.push(run)
            }
            else if (n.nodeName === "a:br") {
                const last = runs[runs.length - 1]
                if (last !== undefined)
                    last.text += "\v"
                else
                    pending += "\v"
            }
            else
                walk(n as Element)
    }
    walk(p)
    if (pending !== "")
        runs.push({ text: pending })
    return runs
}

/**  a paragraph spacing value: points (spcPts, 1/100 pt) or a multiple
     (spcPct, 1/1000 %), undefined when set the other way or not at all  */
const spacingOf = (pPr: Element, tag: string, unit: "a:spcPts" | "a:spcPct"): number | undefined => {
    const val = childOf(childOf(pPr, [tag]), [unit])?.getAttribute("val")
    if (val === null || val === undefined || val === "" || !Number.isFinite(Number(val)))
        return undefined
    return unit === "a:spcPts" ? Number(val) / 100 : Number(val) / 100000
}

/**  the OOXML alignments of a tab stop  */
const TAB_ALIGN_OF: Record<string, "center" | "right" | "decimal"> = { ctr: "center", r: "right", dec: "decimal" }

/**  an EMU length attribute in inches, undefined when absent, invalid or 0  */
const lengthOf = (el: Element, attr: string): number | undefined => {
    const v = Number(el.getAttribute(attr) ?? "")
    return (el.getAttribute(attr) ?? "") === "" || !Number.isFinite(v) || v === 0 ? undefined : emuToInch(v)
}

/**  the hanging indents in EMU a bullet comes with when written by
     pptc and PptxGenJS (27 pt) or PowerPoint (22.5 pt, 18 pt): `marL`
     one per level  */
const BULLET_HANGS = [ 342900, 285750, 228600 ]

/**  a paragraph's indents and tab stops as a paragraph takes them, and
     whether they are a format of their own -- the hanging indent a
     bullet comes with is neither read nor one (`bullet` writes it)  */
const paragraphLayout = (pPr: Element): { layout: Pick<ParaInfo, "indent" | "firstLine" | "tabs">, own: boolean } => {
    const bulleted = childOf(pPr, ["a:buChar", "a:buAutoNum", "a:buBlip"]) !== null
    const hang = -Number(pPr.getAttribute("indent") ?? "0")
    const level = Number(pPr.getAttribute("lvl") ?? "0")
    const standard = bulleted && BULLET_HANGS.includes(hang) && Number(pPr.getAttribute("marL") ?? "0") === hang * (level + 1)
    const indent = standard ? undefined : lengthOf(pPr, "marL")
    const firstLine = standard ? undefined : lengthOf(pPr, "indent")
    const tabs = elements(childOf(pPr, ["a:tabLst"]) ?? pPr, "a:tab").filter((t) => t.parentNode?.nodeName === "a:tabLst")
        .map((t) => {
            const align = TAB_ALIGN_OF[t.getAttribute("algn") ?? "l"]
            return { pos: emuToInch(Number(t.getAttribute("pos") ?? "0") || 0), ...(align !== undefined && { align }) }
        })
    return {
        layout: {
            ...(indent !== undefined && { indent }),
            ...(firstLine !== undefined && { firstLine }),
            ...(tabs.length > 0 && { tabs })
        },
        own: tabs.length > 0 || indent !== undefined || firstLine !== undefined
    }
}

/**  Break a text body into paragraphs and runs, but only when it carries
     explicit run formatting (a per-run font, bold or italic, a language
     other than the element's) -- e.g. a monospace code block, an emphasized
     word or an English term in German text. Returns undefined for plain
     uniform text, where the flat `text` already says everything and the
     extra structure would only be noise. In speaker notes (`structured`)
     a bullet or a level is formatting too -- a placeholder's bullets come
     from its list style, the notes' are the speaker's own.  */
const richParagraphs = (txBody: Element, colors: Record<string, string>, linkOf: LinkOf, lang?: string,
    structured = false): ParaInfo[] | undefined => {
    const paras: ParaInfo[] = []
    let formatted = false
    for (const p of elements(txBody, "a:p")) {
        const runs = paragraphRuns(p, colors, linkOf, lang)
        if (runs.some((rn) => rn.font !== undefined || rn.bold === true || rn.italic === true || rn.underline === true
            || rn.strike === true || rn.superscript === true || rn.subscript === true || rn.highlight !== undefined
            || rn.hyperlink !== undefined || rn.lang !== undefined || rn.charSpacing !== undefined || rn.caps !== undefined
            || rn.gradient !== undefined))
            formatted = true
        const para: ParaInfo = { runs }
        const pPr = firstElement(p, "a:pPr")
        if (pPr !== null) {
            const lvl = pPr.getAttribute("lvl")
            if (lvl !== null && lvl !== "" && Number(lvl) > 0)
                para.level = Number(lvl)
            if (childOf(pPr, ["a:buAutoNum"]) !== null)
                para.bullet = "number"
            else if (childOf(pPr, ["a:buChar"]) !== null)
                para.bullet = true
            else if (childOf(pPr, ["a:buNone"]) !== null)
                para.bullet = false
            const spaceBefore = spacingOf(pPr, "a:spcBef", "a:spcPts")
            const spaceAfter = spacingOf(pPr, "a:spcAft", "a:spcPts")
            const lineSpacing = spacingOf(pPr, "a:lnSpc", "a:spcPct")
            if (spaceBefore !== undefined)
                para.spaceBefore = spaceBefore
            if (spaceAfter !== undefined)
                para.spaceAfter = spaceAfter
            if (lineSpacing !== undefined)
                para.lineSpacing = lineSpacing
            const { layout, own } = paragraphLayout(pPr)
            Object.assign(para, layout)
            if (own || (structured && (para.level !== undefined || para.bullet === true || para.bullet === "number")))
                formatted = true
        }
        paras.push(para)
    }
    return formatted ? paras : undefined
}

/**  the PowerPoint sections of a presentation (`p14:sectionLst`), empty
     when it has none  */
const readSections = (pres: Document): DeckSection[] =>
    elements(pres, "p14:section").map((sec) => ({
        name: sec.getAttribute("name") ?? "",
        id: sec.getAttribute("id") ?? "",
        slideIds: elements(sec, "p14:sldId").map((ref) => Number(ref.getAttribute("id") ?? ""))
    }))

/**
 *  Read the full deck state: slides, shapes, notes and the rev token.
 *
 *  @param archive - opened archive of a .pptx deck
 *  @returns the deck read model (the agent's source of truth)
 */
export const readDeckState = async (archive: DeckArchive): Promise<DeckState> => {
    const themes = archive.themes
    const info = await readTemplateInfo(archive, themes)
    const layoutIndexByName = new Map(info.layouts.map((l) => [l.name, l.index]))
    const pres = await archive.xml("ppt/presentation.xml")
    const presRels = await archive.xml("ppt/_rels/presentation.xml.rels")

    /*  a sldId without its slide part is no slide (an apply removes it)  */
    const slides: SlideInfo[] = []
    const hashParts: string[] = []
    const presTargets = relTargets("ppt/presentation.xml", presRels, archive.zip)
    const listed = slideList(archive.zip, pres, presTargets)
        .flatMap((s) => s.part === null ? [] : [ { id: s.id, part: s.part } ])
    const tableStyles = await readTableStyles(archive, presTargets)
    /*  the authors of the review comments (modern and classic)  */
    const authorsPart = presTargets.find((r) => r.kind === "authors")?.target ?? null
    const classicPart = presTargets.find((r) => r.kind === "commentAuthors")?.target ?? null
    const optXml = async (part: string | null): Promise<Document | null> => {
        const text = part === null ? null : await archive.text(part)
        try {
            return text === null ? null : parseXml(text)
        }
        catch {
            return null
        }
    }
    const authors = commentAuthors(await optXml(authorsPart), await optXml(classicPart))
    const idOfPart = new Map(listed.map((s) => [ s.part, s.id ]))
    const sections = readSections(pres)
    const sectionOf = new Map<number, string>()
    for (const sec of sections)
        for (const id of sec.slideIds)
            if (!sectionOf.has(id))
                sectionOf.set(id, sec.name)
    for (let index = 0; index < listed.length; index++) {
        const { id, part } = listed[index] as { id: number, part: string }
        const partBase = path.posix.basename(part)
        const slideXmlText = await archive.text(part) ?? ""
        hashParts.push(`${id}:${slideXmlText}`,
            await archive.text(`ppt/slides/_rels/${partBase}.rels`) ?? "")
        const doc = parseXml(slideXmlText)

        /*  layout of this slide  */
        /*  missing or malformed relationships read as none (verify reports them)  */
        let slideRels: ReturnType<typeof relTargets>
        try {
            slideRels = relTargets(part, await archive.xml(relsPartOf(part)), archive.zip)
        }
        catch {
            slideRels = []
        }
        const slideRelMap = relMap(slideRels)
        const linkOf: LinkOf = (hlink) => {
            const rel = hlink === null ? undefined : slideRelMap.get(hlink.getAttribute("r:id") ?? "")
            if (hlink === null || rel === undefined)
                return undefined
            if (rel.kind === "hyperlink" && rel.target === null)
                return rel.el.getAttribute("Target") ?? undefined
            const id = rel.kind === "slide" && rel.target !== null ? idOfPart.get(rel.target) : undefined
            return id !== undefined && (hlink.getAttribute("action") ?? "").includes("hlinksldjump") ? `slide:id:${id}` : undefined
        }
        const layoutPart = slideRels.find((r) => r.kind === "slideLayout")?.target ?? null
        let layoutName = ""
        let layoutIndex = -1
        if (layoutPart !== null) {
            const layoutDoc = await archive.xml(layoutPart)
            layoutName = firstElement(layoutDoc, "p:cSld")?.getAttribute("name") ?? ""
            layoutIndex = layoutIndexByName.get(layoutName) ?? -1
        }

        /*  shapes, theme colors resolved through the slide's master  */
        const colors = await themes.palette(part, doc, layoutPart)
        const shapes: ShapeInfo[] = []
        const slots: SlideSlot[] = []
        const textFacts: Record<number, TextFacts> = {}
        let title: string | null = null
        /*  the address and preset geometry of every element by its id
            (the first of an id), for the glue of connectors  */
        const addresses = new Map<string, { el: string | string[], preset: string | null }>()
        const connectors: { shape: ShapeInfo, node: Element }[] = []
        const readNode = async (node: Element, chain: Chain, parents: string[]): Promise<ShapeInfo> => {
            const top = parents.length === 0
            const cNvPr = firstElement(node, "p:cNvPr")
            const ph = node.nodeName === "p:sp" || node.nodeName === "p:pic" ? phFacts(node) : null
            const txBody = node.nodeName === "p:sp" ? firstElement(node, "p:txBody") : null
            const text = txBody === null ? null : drawingText(txBody) || null
            if (top && ph !== null && (ph.kind === "title" || ph.idx === 0))
                title = text
            const shape: ShapeInfo = {
                name: cNvPr?.getAttribute("name") ?? "",
                id: Number(cNvPr?.getAttribute("id") ?? "0"),
                type: node.nodeName === "p:sp"
                    ? (ph !== null ? "placeholder" : (firstElement(node, "a:prstGeom") !== null ? "shape" : "textbox"))
                    : shapeType(node),
                placeholderIdx: ph?.idx ?? null,
                placeholderKind: ph?.kind ?? null,
                frame: top ? shapeFrame(node) : childFrame(node, chain),
                text
            }
            if (top) {
                const slot = slideSlot(node, shape.name, text)
                if (slot !== null)
                    slots.push(slot)
            }
            else
                shape.path = [ ...parents, shape.name ]
            Object.assign(shape, description(node, chain))
            const hyperlink = linkOf(childOf(cNvPr, ["a:hlinkClick"]))
            if (hyperlink !== undefined)
                shape.hyperlink = hyperlink
            if (node.nodeName === "p:sp")
                Object.assign(shape, shapeStyle(node, colors))
            /*  a connector's gradient line (el.add `color`)  */
            const line = node.nodeName === "p:cxnSp" ? outlineOf(childOf(node, ["p:spPr"]), colors).border : undefined
            if (typeof line === "object")
                shape.border = line
            if (node.nodeName === "p:sp" || node.nodeName === "p:pic")
                Object.assign(shape, readEffects(childOf(node, ["p:spPr"]), (el) => colorOf(el, colors)))
            /*  the size and alignment the text box estimate takes  */
            const layout = node.nodeName === "p:sp" ? textLayoutOf(node) : null
            if (layout !== null)
                textFacts[shape.id] = { sizePt: layout.sizePt, align: layout.align }
            if (node.nodeName === "p:sp" || node.nodeName === "p:cxnSp")
                Object.assign(shape, lineEnds(node))
            if (node.nodeName === "p:sp" || node.nodeName === "p:cxnSp" || node.nodeName === "p:pic")
                Object.assign(shape, dashOf(node))
            const textDirection = txBody === null ? undefined
                : textDirectionOf(childOf(txBody, ["a:bodyPr"])?.getAttribute("vert"))
            if (textDirection !== undefined)
                shape.textDirection = textDirection
            if (txBody !== null)
                Object.assign(shape, bodyLayout(childOf(txBody, ["a:bodyPr"])))
            if (node.nodeName === "p:sp" || shape.type === "table") {
                const lang = firstElement(node, "a:rPr")?.getAttribute("lang")
                if (lang !== null && lang !== undefined && lang !== "")
                    shape.lang = lang
            }
            /*  an updating date: the format of its first date field  */
            const date = txBody === null ? undefined
                : elements(txBody, "a:fld").map((f) => f.getAttribute("type") ?? "").find((t) => /^datetime\d*$/.test(t))
            if (date !== undefined)
                shape.dateFormat = date
            if (txBody !== null) {
                const paras = richParagraphs(txBody, colors, linkOf, shape.lang)
                if (paras !== undefined)
                    shape.paragraphs = paras
            }
            if (node.nodeName === "p:pic") {
                const embed = firstElement(node, "a:blip")?.getAttribute("r:embed")
                const tgt = embed === null || embed === undefined ? null : slideRelMap.get(embed)?.target ?? null
                if (tgt !== null)
                    shape.image = path.posix.basename(tgt)
                const src = childOf(childOf(node, [ "p:blipFill" ]), [ "a:srcRect" ])
                const inset = (a: string): number => Number(src?.getAttribute(a) ?? "0") || 0
                const focus = src === null ? null : focusOf({ l: inset("l"), t: inset("t"), r: inset("r"), b: inset("b") })
                if (focus !== null)
                    shape.focus = focus
            }
            if (shape.type === "table") {
                shape.table = tableCells(node)
                const grid = firstElement(node, "a:tblGrid")
                if (grid !== null)
                    shape.colWidths = elements(grid, "a:gridCol")
                        .map((c) => emuToInch(Number(c.getAttribute("w"))))
                shape.rowHeights = elements(node, "a:tr").map((tr) => emuToInch(Number(tr.getAttribute("h") ?? "0") || 0))
                Object.assign(shape, tableLayout(node, colors, tableStyles.styles))
            }
            /*  a SmartArt graphic: its layout and node texts  */
            const relIds = node.nodeName === "p:graphicFrame" ? firstElement(node, "dgm:relIds") : null
            if (relIds !== null) {
                const data = await optXml(slideRelMap.get(relIds.getAttribute("r:dm") ?? "")?.target ?? null)
                const layout = smartArtLayout(await optXml(slideRelMap.get(relIds.getAttribute("r:lo") ?? "")?.target ?? null))
                if (data !== null)
                    shape.smartArt = { ...layout !== null && { layout }, nodes: smartArtNodes(data) }
            }
            if (shape.type === "chart") {
                const rid = firstElement(node, "c:chart")?.getAttribute("r:id") ?? ""
                const chart = await chartData(archive, slideRelMap.get(rid)?.target ?? null)
                if (chart !== null)
                    shape.chart = chart
            }
            const id = cNvPr?.getAttribute("id") ?? ""
            if (!addresses.has(id))
                addresses.set(id, { el: top ? shape.name : shape.path ?? [], preset: presetOf(node) })
            if (node.nodeName === "p:cxnSp")
                connectors.push({ shape, node })
            if (node.nodeName === "p:grpSp") {
                const xf = xfrmOf(node)
                if (xf?.flipH === true)
                    shape.flipH = true
                if (xf?.flipV === true)
                    shape.flipV = true
                const inner = childChain(chain, node)
                const children: ShapeInfo[] = []
                for (const child of shapeChildren(node))
                    children.push(await readNode(child, inner, [ ...parents, shape.name ]))
                shape.children = children
            }
            return shape
        }
        const spTree = firstElement(doc, "p:spTree")
        for (const node of spTree === null ? [] : shapeChildren(spTree))
            shapes.push(await readNode(node, [], []))

        /*  the glue and path of the connectors  */
        for (const { shape, node } of connectors) {
            const cNvCxnSpPr = firstElement(node, "p:cNvCxnSpPr")
            for (const [ key, tag ] of [ [ "from", "a:stCxn" ], [ "to", "a:endCxn" ] ] as const) {
                const cxn = childOf(cNvCxnSpPr, [ tag ])
                const end = cxn === null ? undefined : addresses.get(cxn.getAttribute("id") ?? "")
                if (cxn === null || end === undefined)
                    continue
                const idx = Number(cxn.getAttribute("idx") ?? "0")
                const side = sideOfSite(end.preset, idx)
                shape[key] = { el: end.el, ...(side !== null ? { side } : { site: idx }) }
            }
            const route = routeOf(presetOf(node))
            if (route !== null)
                shape.route = route
        }

        /*  speaker notes  */
        const notesPart = slideRels.find((r) => r.kind === "notesSlide")?.target ?? null
        let notes: string | null = null
        let notesParagraphs: ParaInfo[] | undefined
        if (notesPart !== null) {
            const notesText = await archive.text(notesPart)
            if (notesText !== null) {
                const notesDoc = parseXml(notesText)
                const body = elements(notesDoc, "p:sp")
                    .find((sp) => phFacts(sp)?.kind === "body")
                notes = body === undefined ? null : (drawingText(body) || null)
                const txBody = body === undefined ? null : firstElement(body, "p:txBody")
                if (notes !== null && txBody !== null) {
                    /*  theme colours resolve through the first master's theme  */
                    const lang = firstElement(txBody, "a:rPr")?.getAttribute("lang")
                    notesParagraphs = richParagraphs(txBody, await themes.palette(), () => undefined,
                        lang === null || lang === undefined || lang === "" ? undefined : lang, true)
                }
            }
        }
        /*  slide visibility: `show="0"` (or "false") on the <p:sld> root is PowerPoint's
            "Hide Slide". Absent (or "1") means visible.  */
        const show = doc.documentElement?.getAttribute("show")
        const hidden = show === "0" || show === "false"
        /*  the animations, their targets by element address  */
        const animations = slideAnimations(doc, (spid) => addresses.get(spid)?.el ?? null)
        const transition = readTransition(doc)
        const background = readBackground(doc, (el) => colorOf(el, colors), (rid) => {
            const target = slideRelMap.get(rid)?.target ?? null
            return target === null ? null : path.posix.basename(target)
        })
        /*  the review comments  */
        const comments: CommentInfo[] = []
        for (const rel of slideRels.filter((r) => r.kind === "comments" && r.target !== null)) {
            const cm = await optXml(rel.target)
            if (cm !== null)
                comments.push(...readComments(cm, authors))
        }
        slides.push({ id, index, title, layoutName, layoutIndex, shapes, notes, ...notesParagraphs !== undefined && { notesParagraphs },
            hidden, part, section: sectionOf.get(id) ?? null,
            slots, textFacts, ...animations !== null && { animations }, ...transition !== null && { transition },
            ...background !== undefined && { background },
            ...comments.length > 0 && { comments } })
    }

    /*  custom document properties: the deck's self-describing memory  */
    const customProps: Record<string, string> = {}
    const customXml = await archive.text("docProps/custom.xml")
    if (customXml !== null)
        for (const p of elements(parseXml(customXml), "property")) {
            const name = p.getAttribute("name")
            if (name !== null && name !== "")
                customProps[name] = firstElement(p, "vt:lpwstr")?.textContent ?? ""
        }

    const charts = slides.flatMap((s) => s.shapes.flatMap((sh) => sh.chart === undefined ? [] : [ [ s.id, sh.name, sh.chart ] ]))
    const layoutSlots = await readLayoutSlots(archive)
    return {
        file: archive.file,
        /*  notes live in their own part: hash them too, or a notes-only edit
            by someone else would pass an --expect-rev check  */
        rev: contentHash(...hashParts, JSON.stringify(slides.map((s) => [ s.id, s.notes ])),
            /*  the format of rich notes too (plain decks hash as before)  */
            ...(slides.some((s) => s.notesParagraphs !== undefined)
                ? [ JSON.stringify(slides.map((s) => s.notesParagraphs ?? null)) ] : []),
            ...(sections.length > 0 ? [ JSON.stringify(sections) ] : []),
            /*  chart data lives in the chart parts: hash it too, or a data
                edit would pass an --expect-rev check  */
            ...(charts.length > 0 ? [ JSON.stringify(charts) ] : []),
            /*  the review comments live in their own parts too  */
            ...(slides.some((s) => s.comments !== undefined) ? [ JSON.stringify(slides.map((s) => s.comments ?? null)) ] : [])),
        slideSize: info.slideSize,
        slides,
        sections,
        customProps,
        layoutSlots: layoutSlots.slots,
        layoutBands: layoutSlots.bands,
        ...(tableStyles.styles.length > 0 && { tableStyles: tableStyles.styles }),
        ...(tableStyles.def !== null && { defaultTableStyle: tableStyles.def })
    }
}
