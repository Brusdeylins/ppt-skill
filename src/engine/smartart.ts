/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/smartart: the text of a SmartArt graphic. Its data part
**  (`dgm:dataModel`) holds the nodes -- points of type `node` or `asst`
**  with their text (`dgm:t`) -- in a tree of `parOf` connections from the
**  document point; its drawing part (`dsp:drawing`, Microsoft's cache of
**  the laid-out shapes, named by the data part's `dsp:dataModelExt`)
**  shows each node's text in the shapes its `presOf` connections lead to.
**  pptc reads the nodes for `state` and replaces text in both parts
**  alike, so PowerPoint shows the new text without laying the graphic
**  out anew; the layout stays.
*/

import type { Document, Element } from "@xmldom/xmldom"
import { drawingText, elements, firstElement } from "./xml.js"

/**  one node of a SmartArt graphic: its text and its depth in the tree
     (0: a top-level node)  */
export interface SmartArtNode {
    text: string
    level: number
}

/**  the content points of a data model: nodes and assistants  */
const CONTENT = [ "node", "asst" ]

/**  the text of a point (its `dgm:t`, paragraphs joined by newlines)  */
const pointText = (pt: Element): string => {
    const t = firstElement(pt, "dgm:t")
    return t === null ? "" : drawingText(t)
}

/**
 *  The nodes of a SmartArt graphic in their order: the tree of `parOf`
 *  connections walked depth first from the document point, children by
 *  their order.
 *
 *  @param data - the data part (`dgm:dataModel`)
 *  @returns the nodes with their text and level
 */
export const smartArtNodes = (data: Document): SmartArtNode[] => {
    const points = new Map(elements(data, "dgm:pt").map((pt) => [ pt.getAttribute("modelId") ?? "", pt ]))
    const children = new Map<string, { id: string, ord: number }[]>()
    for (const cxn of elements(data, "dgm:cxn"))
        if ((cxn.getAttribute("type") ?? "parOf") === "parOf") {
            const src = cxn.getAttribute("srcId") ?? ""
            children.set(src, [ ...children.get(src) ?? [], { id: cxn.getAttribute("destId") ?? "", ord: Number(cxn.getAttribute("srcOrd") ?? "0") } ])
        }
    const out: SmartArtNode[] = []
    const seen = new Set<string>()
    const walk = (id: string, level: number): void => {
        for (const child of [ ...children.get(id) ?? [] ].sort((a, b) => a.ord - b.ord)) {
            const pt = points.get(child.id)
            if (pt === undefined || seen.has(child.id) || !CONTENT.includes(pt.getAttribute("type") ?? "node"))
                continue
            seen.add(child.id)
            out.push({ text: pointText(pt), level })
            walk(child.id, level + 1)
        }
    }
    for (const doc of elements(data, "dgm:pt").filter((pt) => pt.getAttribute("type") === "doc"))
        walk(doc.getAttribute("modelId") ?? "", 0)
    return out
}

/**
 *  The name of a SmartArt layout: the last segment of its unique id
 *  (`urn:microsoft.com/office/officeart/2005/8/layout/default` is
 *  "default").
 *
 *  @param layout - the layout part (`dgm:layoutDef`), null when missing
 *  @returns the name, null when the layout names none
 */
export const smartArtLayout = (layout: Document | null): string | null => {
    const id = layout?.documentElement?.getAttribute("uniqueId") ?? ""
    return id === "" ? null : id.slice(id.lastIndexOf("/") + 1)
}

/**
 *  The drawing shapes whose text is not their node's: a shape the
 *  `presOf` connections give exactly one node shows that node's text.
 *  A text.replace changes both parts alike, so it adds none.
 *
 *  @param data - the data part
 *  @param drawing - the drawing part
 *  @returns the model ids of the shapes that differ
 */
export const unlikeShapes = (data: Document, drawing: Document): string[] => {
    const points = new Map(elements(data, "dgm:pt").map((pt) => [ pt.getAttribute("modelId") ?? "", pt ]))
    const sources = new Map<string, string[]>()
    for (const cxn of elements(data, "dgm:cxn").filter((c) => c.getAttribute("type") === "presOf")) {
        const dest = cxn.getAttribute("destId") ?? ""
        sources.set(dest, [ ...sources.get(dest) ?? [], cxn.getAttribute("srcId") ?? "" ])
    }
    return elements(drawing, "dsp:sp").flatMap((sp) => {
        const id = sp.getAttribute("modelId") ?? ""
        const src = sources.get(id) ?? []
        const node = src.length === 1 ? points.get(src[0] as string) : undefined
        const txBody = firstElement(sp, "dsp:txBody")
        return node === undefined || txBody === null || drawingText(txBody) === pointText(node) ? [] : [ id ]
    })
}
