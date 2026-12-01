/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/theme: the one resolver of theme colors the reader and the
**  element generator share. A slide's theme is the theme of its slide
**  master (slide -> layout -> master -> theme), never the first theme part
**  of the archive (it may belong to the notes or handout master); its color
**  slots go through the master's color map, overridden by the layout's
**  and then the slide's color map override.
*/

import type JSZip from "jszip"
import type { Document, Element } from "@xmldom/xmldom"
import { findPart, partText, relMap, relTargets, relsPartOf } from "./parts.js"
import type { Rel } from "./parts.js"
import { elements, firstElement, parseXml } from "./xml.js"

/**  the slots a color map maps, with the scheme slot each maps to by
     default  */
const MAPPED: Record<string, string> = {
    bg1: "lt1", tx1: "dk1", bg2: "lt2", tx2: "dk2",
    accent1: "accent1", accent2: "accent2", accent3: "accent3",
    accent4: "accent4", accent5: "accent5", accent6: "accent6",
    hlink: "hlink", folHlink: "folHlink"
}

/**  the theme of a slide master  */
interface MasterTheme {
    /**  the theme part, null when the master has none  */
    theme: string | null
    /**  the theme's color scheme (`schemeColors`)  */
    scheme: Record<string, string>
    /**  the master's color map: mapped slot to scheme slot  */
    clrMap: Record<string, string>
}

/**
 *  The color scheme of a theme: each slot (dk1, lt1, ..., folHlink) as
 *  written, upper case -- an `a:srgbClr` value or a system color's last
 *  color.
 *
 *  @param theme - the theme DOM
 *  @returns the slots that carry a color
 */
export const schemeColors = (theme: Document): Record<string, string> => {
    const colors: Record<string, string> = {}
    const scheme = firstElement(theme, "a:clrScheme")
    for (let n = scheme?.firstChild ?? null; n !== null; n = n.nextSibling) {
        if (n.nodeType !== 1)
            continue
        const val = firstElement(n as Element, "a:srgbClr")?.getAttribute("val")
            ?? firstElement(n as Element, "a:sysClr")?.getAttribute("lastClr")
        if (val !== null && val !== undefined)
            colors[n.nodeName.replace(/^a:/, "")] = val.toUpperCase()
    }
    return colors
}

/**  the mapping attributes a color map element sets  */
const mapping = (el: Element | null): Record<string, string> => {
    const out: Record<string, string> = {}
    for (const slot of Object.keys(MAPPED)) {
        const to = el?.getAttribute(slot) ?? ""
        if (to !== "")
            out[slot] = to
    }
    return out
}

/**  the color map override of a slide or layout, empty when it follows
     the master (`a:masterClrMapping`) or has none  */
const override = (doc: Document | null): Record<string, string> => {
    const ovr = doc === null ? null : firstElement(doc, "p:clrMapOvr")
    return mapping(ovr === null ? null : firstElement(ovr, "a:overrideClrMapping"))
}

/**
 *  Resolve the theme colors of a deck's slides, layouts and masters.
 *  Parts and their relationships are read once per resolver; a missing or
 *  broken part reads as none (the slide then takes the first master's
 *  theme). A resolver caches what it read: it serves one unchanging
 *  archive, never one that is written after it read it.
 */
export class ThemeResolver {
    private readonly docs = new Map<string, Promise<Document | null>>()
    private readonly rels = new Map<string, Promise<Rel[]>>()
    private readonly masters = new Map<string, Promise<MasterTheme>>()
    private first: Promise<string | null> | null = null

    /**
     *  @param zip - the deck archive
     *  @param load - the parser of a part (an existing part name) whose
     *                DOMs to share, e.g. a `DeckArchive`'s cache; throws
     *                when the part is malformed. Default: parse the part.
     */
    constructor(
        private readonly zip: JSZip,
        private readonly load: (part: string) => Promise<Document> =
            async (part) => parseXml(await partText(zip, part))
    ) {}

    /**  the DOM of a part, null when missing or malformed  */
    private doc(part: string): Promise<Document | null> {
        let doc = this.docs.get(part)
        if (doc === undefined) {
            doc = (async (): Promise<Document | null> => {
                try {
                    const name = findPart(this.zip, part)
                    return name === null ? null : await this.load(name)
                }
                catch {
                    return null
                }
            })()
            this.docs.set(part, doc)
        }
        return doc
    }

    /**  the relationships of a part, none when its rels part is missing
         or malformed  */
    private relsOf(part: string): Promise<Rel[]> {
        let rels = this.rels.get(part)
        if (rels === undefined) {
            rels = (async (): Promise<Rel[]> => {
                const name = findPart(this.zip, relsPartOf(part))
                const doc = name === null ? null : await this.doc(name)
                try {
                    return doc === null ? [] : relTargets(part, doc, this.zip)
                }
                catch {
                    return []
                }
            })()
            this.rels.set(part, rels)
        }
        return rels
    }

    /**  the target of a part's first relationship of a kind  */
    private async related(part: string, kind: string): Promise<string | null> {
        const target = (await this.relsOf(part)).find((r) => r.kind === kind)?.target ?? null
        return target === null ? null : findPart(this.zip, target)
    }

    /**
     *  The first slide master of the deck: the first of the presentation's
     *  master list, else the first master part by name.
     *
     *  @returns the master part, null when the deck has none
     */
    firstMaster(): Promise<string | null> {
        this.first ??= (async (): Promise<string | null> => {
            const pres = await this.doc("ppt/presentation.xml")
            const presRels = relMap(await this.relsOf("ppt/presentation.xml"))
            const listed = (pres === null ? [] : elements(pres, "p:sldMasterId"))
                .map((m) => presRels.get(m.getAttribute("r:id") ?? "")?.target ?? null)
                .find((part): part is string => part !== null && findPart(this.zip, part) !== null)
            return listed ?? Object.keys(this.zip.files)
                .filter((f) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(f))
                .sort((a, b) => a.localeCompare(b, "en", { numeric: true }))[0] ?? null
        })()
        return this.first
    }

    /**  the theme and color map of a slide master  */
    private master(part: string): Promise<MasterTheme> {
        let master = this.masters.get(part)
        if (master === undefined) {
            master = (async (): Promise<MasterTheme> => {
                const theme = await this.related(part, "theme")
                const themeDoc = theme === null ? null : await this.doc(theme)
                const doc = await this.doc(part)
                return {
                    theme: themeDoc === null ? null : theme,
                    scheme: themeDoc === null ? {} : schemeColors(themeDoc),
                    clrMap: mapping(doc === null ? null : firstElement(doc, "p:clrMap"))
                }
            })()
            this.masters.set(part, master)
        }
        return master
    }

    /**
     *  The theme part of the deck's first slide master -- the theme of the
     *  template as a whole.
     *
     *  @returns the theme part, null when it does not resolve
     */
    async templateTheme(): Promise<string | null> {
        const master = await this.firstMaster()
        return master === null ? null : (await this.master(master)).theme
    }

    /**
     *  The theme colors of a slide, layout or master as RRGGBB (as the
     *  theme writes them, upper case): the scheme slots of its master's
     *  theme, and the mapped slots (`tx1`, `bg1`, `tx2`, `bg2`, accents,
     *  links) through the master's color map, overridden by the layout's
     *  and the slide's. Without a part: those of the first master.
     *
     *  @param part - a slide, layout or master part
     *  @param doc - the part's DOM when already parsed
     *  @param layoutPart - the slide's layout part (its first
     *                      `slideLayout` relationship's target) when
     *                      already known, null when it has none
     *  @returns the slots that resolve
     */
    async palette(part?: string, doc?: Document, layoutPart?: string | null): Promise<Record<string, string>> {
        let layout: string | null = null
        let master: string | null = null
        let own: Document | null = null
        if (part !== undefined) {
            if (/^ppt\/slideMasters\//.test(part))
                master = part
            else {
                own = doc ?? await this.doc(part)
                if (/^ppt\/slideLayouts\//.test(part))
                    layout = part
                else if (layoutPart !== undefined)
                    layout = layoutPart === null ? null : findPart(this.zip, layoutPart)
                else
                    layout = await this.related(part, "slideLayout")
                master = layout === null ? null : await this.related(layout, "slideMaster")
            }
        }
        master ??= await this.firstMaster()
        if (master === null)
            return {}
        const { scheme, clrMap } = await this.master(master)
        const map = {
            ...clrMap,
            ...(layout === null || layout === part ? {} : override(await this.doc(layout))),
            ...override(own)
        }
        const out = { ...scheme }
        for (const [ slot, fallback ] of Object.entries(MAPPED)) {
            const val = scheme[map[slot] ?? fallback]
            if (val !== undefined)
                out[slot] = val
        }
        return out
    }
}

/**  an RRGGBB color as HSL (0..1 each)  */
const toHsl = ([ r, g, b ]: number[]): [ number, number, number ] => {
    const max = Math.max(r as number, g as number, b as number)
    const min = Math.min(r as number, g as number, b as number)
    const l = (max + min) / 2
    const d = max - min
    if (d === 0)
        return [ 0, 0, l ]
    const s = d / (1 - Math.abs(2 * l - 1))
    const h = max === r ? ((g as number) - (b as number)) / d + ((g as number) < (b as number) ? 6 : 0)
        : max === g ? ((b as number) - (r as number)) / d + 2 : ((r as number) - (g as number)) / d + 4
    return [ h / 6, s, l ]
}

/**  HSL (0..1 each) as RGB (0..1 each)  */
const fromHsl = ([ h, s, l ]: [ number, number, number ]): number[] => {
    const c = (1 - Math.abs(2 * l - 1)) * s
    const at = (n: number): number => {
        const k = (n + h * 12) % 12
        return l - c / 2 * Math.max(-1, Math.min(k - 3, 9 - k, 1))
    }
    return [ at(0), at(8), at(4) ]
}

/**  a channel between sRGB and linear RGB (scRGB, where tint and shade
     apply)  */
const toLinear = (c: number): number => c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4
const toSrgb = (c: number): number => c <= 0.0031308 ? c * 12.92 : 1.055 * c ** (1 / 2.4) - 0.055

/**
 *  The color a DrawingML color element shows: its RRGGBB with the color
 *  modifiers PowerPoint writes for theme color variants applied in order
 *  -- `lumMod`/`lumOff` (lighter/darker), `tint`, `shade`; other
 *  modifiers (alpha among them) leave it as it is.
 *
 *  @param hex - the base color RRGGBB
 *  @param color - the color element (`a:schemeClr`, `a:srgbClr`, ...)
 *  @returns the modified color RRGGBB, upper case
 */
export const modifiedColor = (hex: string, color: Element): string => {
    let rgb = [ 0, 2, 4 ].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255)
    if (rgb.some((c) => !Number.isFinite(c)))
        return hex.toUpperCase()
    for (let n = color.firstChild; n !== null; n = n.nextSibling) {
        if (n.nodeType !== 1)
            continue
        const val = Number((n as Element).getAttribute("val")) / 100000
        if (!Number.isFinite(val))
            continue
        const hsl = toHsl(rgb)
        switch (n.nodeName) {
            case "a:lumMod":
                rgb = fromHsl([ hsl[0], hsl[1], Math.min(1, Math.max(0, hsl[2] * val)) ])
                break
            case "a:lumOff":
                rgb = fromHsl([ hsl[0], hsl[1], Math.min(1, Math.max(0, hsl[2] + val)) ])
                break
            case "a:tint":
                rgb = rgb.map((c) => toSrgb(1 - (1 - toLinear(c)) * val))
                break
            case "a:shade":
                rgb = rgb.map((c) => toSrgb(toLinear(c) * val))
                break
            default:
                break
        }
    }
    return rgb.map((c) => Math.round(Math.min(1, Math.max(0, c)) * 255).toString(16).padStart(2, "0")).join("").toUpperCase()
}
