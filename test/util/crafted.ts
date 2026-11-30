/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  test/util/crafted: synthetic slide content as PowerPoint writes it and
**  el.add makes none of -- groups (scaled child space, nested) and
**  connectors glued to shapes (`p:cxnSp` with `a:stCxn`/`a:endCxn`) --,
**  crafted into a slide of a deck made from the neutral fixture.
*/

import { craftSlide } from "./elements.js"

/**  EMU per inch  */
const IN = 914400

/**  an autoshape with a preset geometry, a frame in inches and text  */
export const sp = (id: number, name: string, prst: string, x: number, y: number, w: number, h: number, text = name): string =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`
    + `<p:spPr><a:xfrm><a:off x="${Math.round(x * IN)}" y="${Math.round(y * IN)}"/><a:ext cx="${Math.round(w * IN)}" cy="${Math.round(h * IN)}"/></a:xfrm>`
    + `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill>`
    + "<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"336699\"/></a:solidFill></a:ln></p:spPr>"
    + `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="de-DE"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`

/**  a group; its child space is `ch` (inches), its frame on the slide
     `x, y, w, h`  */
export const grp = (id: number, name: string, frame: [ number, number, number, number ], ch: [ number, number, number, number ],
    children: string): string =>
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
    + `<p:grpSpPr><a:xfrm><a:off x="${Math.round(frame[0] * IN)}" y="${Math.round(frame[1] * IN)}"/>`
    + `<a:ext cx="${Math.round(frame[2] * IN)}" cy="${Math.round(frame[3] * IN)}"/>`
    + `<a:chOff x="${Math.round(ch[0] * IN)}" y="${Math.round(ch[1] * IN)}"/>`
    + `<a:chExt cx="${Math.round(ch[2] * IN)}" cy="${Math.round(ch[3] * IN)}"/></a:xfrm></p:grpSpPr>${children}</p:grpSp>`

/**  a connector as PowerPoint writes it: glued ends (`[id, idx]`), a
     preset connector geometry and its box (inches)  */
export const cxn = (id: number, name: string, prst: string, box: [ number, number, number, number ],
    flips: { flipH?: boolean, flipV?: boolean }, st: [ number, number ] | null, end: [ number, number ] | null): string =>
    `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvCxnSpPr>`
    + (st === null ? "" : `<a:stCxn id="${st[0]}" idx="${st[1]}"/>`)
    + (end === null ? "" : `<a:endCxn id="${end[0]}" idx="${end[1]}"/>`)
    + "</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>"
    + `<p:spPr><a:xfrm${flips.flipH === true ? " flipH=\"1\"" : ""}${flips.flipV === true ? " flipV=\"1\"" : ""}>`
    + `<a:off x="${Math.round(box[0] * IN)}" y="${Math.round(box[1] * IN)}"/><a:ext cx="${Math.round(box[2] * IN)}" cy="${Math.round(box[3] * IN)}"/></a:xfrm>`
    + `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:ln w="19050"><a:solidFill><a:srgbClr val="222222"/></a:solidFill>`
    + "<a:tailEnd type=\"triangle\"/></a:ln></p:spPr></p:cxnSp>"

/**
 *  The diagram slide: a group "Gruppe" (child space scaled by 0.5) with
 *  the rectangles "Kind A" and "Kind B" and a nested group "Innen" with
 *  "Kind C"; the rectangle "Box", the ellipse "Kreis"; the connector
 *  "Pfeil" glued from Box's bottom to Kreis' top, "Bogen" (elbow) from
 *  Kind B's right to Box's left, and the free line "Frei".
 *
 *  - Gruppe: slide 1,1 3x1.5 -- child space 0,0 6x3
 *  - Kind A: child 0,0 2x2 -- slide 1,1 1x1; Kind B: child 4,0 2x2 -- slide 3,1 1x1
 *  - Innen: child 0,2.5 2x0.5 (child space 0,0 2x0.5) -- Kind C: slide 1,2.25 1x0.25
 *  - Box: 6,1 2x1; Kreis (ellipse): 5,4 1x1
 *
 *  @returns the shape tree content
 */
export const diagram = (base = 900, texts: (name: string) => string = (name) => name): string =>
    grp(base, "Gruppe", [ 1, 1, 3, 1.5 ], [ 0, 0, 6, 3 ],
        sp(base + 1, "Kind A", "rect", 0, 0, 2, 2, texts("Kind A")) + sp(base + 2, "Kind B", "roundRect", 4, 0, 2, 2, texts("Kind B"))
        + grp(base + 3, "Innen", [ 0, 2.5, 2, 0.5 ], [ 0, 0, 2, 0.5 ], sp(base + 4, "Kind C", "rect", 0, 0, 2, 0.5, texts("Kind C"))))
    + sp(base + 10, "Box", "rect", 6, 1, 2, 1, texts("Box"))
    + sp(base + 11, "Kreis", "ellipse", 5, 4, 1, 1, texts("Kreis"))
    + cxn(base + 20, "Pfeil", "straightConnector1", [ 5.5, 2, 1.5, 2 ], { flipH: true }, [ base + 10, 2 ], [ base + 11, 0 ])
    + cxn(base + 21, "Bogen", "bentConnector3", [ 4, 1.5, 2, 0 ], {}, [ base + 2, 3 ], [ base + 10, 1 ])
    + cxn(base + 22, "Frei", "straightConnector1", [ 1, 5, 2, 0 ], {}, null, null)

/**
 *  Craft the diagram into a slide of a deck.
 *
 *  @param deck - the deck path
 *  @param index - the slide index
 *  @param base - the shape id of its group (the others follow it)
 *  @param texts - the text of each shape by its name
 */
export const craftDiagram = async (deck: string, index: number, base = 900,
    texts: (name: string) => string = (name) => name): Promise<void> => {
    await craftSlide(deck, index, (xml) => xml.replace("</p:spTree>", `${diagram(base, texts)}</p:spTree>`))
}
