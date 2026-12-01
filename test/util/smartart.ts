/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  test/util/smartart: a synthetic SmartArt graphic on a slide, in the
**  structure PowerPoint writes -- a graphic frame naming the data,
**  layout, style and colour parts; the data model (document point, nodes
**  with their transition points, `parOf` connections, a presentation
**  point per node with its `presOf` connection, the drawing named by
**  `dsp:dataModelExt`); the drawing cache with one shape per node. The
**  layout, style and colour parts are minimal stand-ins (pptc never
**  reads them but for the layout's id), the texts neutral.
*/

import { readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import JSZip from "jszip"
import { stateOf } from "./elements.js"

const NS = "xmlns:dgm=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\" "
    + "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
    + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const XML = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"

/**  a model id of the synthetic graphic  */
const id = (n: number): string => `{00000000-0000-4000-8000-${String(n).padStart(12, "0")}}`

/**  a text body of the data model or the drawing  */
const body = (tag: string, text: string): string =>
    `<${tag}><a:bodyPr/><a:lstStyle/>${text.split("\n").map((p) => p === ""
        ? "<a:p><a:endParaRPr lang=\"en-US\"/></a:p>" : `<a:p><a:r><a:rPr lang="en-US"/><a:t>${p}</a:t></a:r></a:p>`).join("")}</${tag}>`

/**
 *  The parts of a SmartArt graphic.
 *
 *  @param nodes - the nodes with their text and level (0: top level)
 *  @param drawingRel - the slide's relationship id of the drawing part
 *  @returns the data and drawing part XML
 */
export const smartArtParts = (nodes: { text: string, level: number }[], drawingRel: string): { data: string, drawing: string } => {
    const pts: string[] = [ `<dgm:pt modelId="${id(1)}" type="doc"><dgm:prSet loTypeId="urn:microsoft.com/office/officeart/2005/8/layout/default" `
        + "loCatId=\"list\" qsTypeId=\"urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1\" qsCatId=\"simple\" "
        + "csTypeId=\"urn:microsoft.com/office/officeart/2005/8/colors/accent1_2\" csCatId=\"accent1\" phldr=\"1\"/><dgm:spPr/>"
        + `${body("dgm:t", "")}</dgm:pt>` ]
    const cxns: string[] = []
    const shapes: string[] = []
    const parents: number[] = [ 1 ]
    const order = new Map<number, number>()
    nodes.forEach((node, i) => {
        const n = 100 + i * 10
        const parent = parents[node.level] ?? 1
        parents[node.level + 1] = n
        const ord = order.get(parent) ?? 0
        order.set(parent, ord + 1)
        pts.push(`<dgm:pt modelId="${id(n)}"><dgm:prSet phldrT="[Text]"/><dgm:spPr/>${body("dgm:t", node.text)}</dgm:pt>`,
            `<dgm:pt modelId="${id(n + 1)}" type="parTrans" cxnId="${id(n + 3)}"><dgm:prSet/><dgm:spPr/>${body("dgm:t", "")}</dgm:pt>`,
            `<dgm:pt modelId="${id(n + 2)}" type="sibTrans" cxnId="${id(n + 3)}"><dgm:prSet/><dgm:spPr/>${body("dgm:t", "")}</dgm:pt>`,
            `<dgm:pt modelId="${id(n + 4)}" type="pres"><dgm:prSet presAssocID="${id(n)}" presName="node" presStyleLbl="node1" `
                + `presStyleIdx="${i}" presStyleCnt="${nodes.length}"/><dgm:spPr/></dgm:pt>`)
        cxns.push(`<dgm:cxn modelId="${id(n + 3)}" srcId="${id(parent)}" destId="${id(n)}" srcOrd="${ord}" destOrd="0" `
            + `parTransId="${id(n + 1)}" sibTransId="${id(n + 2)}"/>`,
            `<dgm:cxn modelId="${id(n + 5)}" type="presOf" srcId="${id(n)}" destId="${id(n + 4)}" srcOrd="0" destOrd="0" presId="urn:x"/>`)
        shapes.push(`<dsp:sp modelId="${id(n + 4)}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr>`
            + `<a:xfrm><a:off x="${i * 2000000}" y="0"/><a:ext cx="1800000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
            + "</dsp:spPr><dsp:style><a:lnRef idx=\"2\"><a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/></a:lnRef><a:fillRef idx=\"1\"><a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/>"
            + "</a:fillRef><a:effectRef idx=\"0\"><a:scrgbClr r=\"0\" g=\"0\" b=\"0\"/></a:effectRef><a:fontRef idx=\"minor\"><a:schemeClr val=\"lt1\"/>"
            + `</a:fontRef></dsp:style>${body("dsp:txBody", node.text)}<dsp:txXfrm><a:off x="${i * 2000000}" y="0"/><a:ext cx="1800000" cy="1000000"/>`
            + "</dsp:txXfrm></dsp:sp>")
    })
    const data = `${XML}<dgm:dataModel ${NS}><dgm:ptLst>${pts.join("")}</dgm:ptLst><dgm:cxnLst>${cxns.join("")}</dgm:cxnLst><dgm:bg/>`
        + "<dgm:whole/><dgm:extLst><a:ext uri=\"http://schemas.microsoft.com/office/drawing/2008/diagram\">"
        + "<dsp:dataModelExt xmlns:dsp=\"http://schemas.microsoft.com/office/drawing/2008/diagram\" "
        + `relId="${drawingRel}" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`
    const drawing = `${XML}<dsp:drawing xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" `
        + "xmlns:dsp=\"http://schemas.microsoft.com/office/drawing/2008/diagram\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
        + "<dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id=\"0\" name=\"\"/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>"
        + `${shapes.join("")}</dsp:spTree></dsp:drawing>`
    return { data, drawing }
}

/**  the content types of the SmartArt parts  */
const TYPES: Record<string, string> = {
    data: "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml",
    layout: "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml",
    quickStyle: "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml",
    colors: "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml",
    drawing: "application/vnd.ms-office.drawingml.diagramDrawing+xml"
}

/**
 *  Put a synthetic SmartArt graphic onto a slide of a deck.
 *
 *  @param deck - the deck path
 *  @param index - the slide index
 *  @param name - the graphic frame's name
 *  @param nodes - the nodes with their text and level
 *  @param n - the number of the parts (`data<n>.xml`, ...)
 */
export const craftSmartArt = async (deck: string, index: number, name: string, nodes: { text: string, level: number }[],
    n = 1): Promise<void> => {
    const part = ((await stateOf(deck)).slides[index] as { part: string }).part
    const zip = await JSZip.loadAsync(readFileSync(deck))
    const rid = (kind: string): string => `rIdSa${n}${kind}`
    const { data, drawing } = smartArtParts(nodes, rid("drawing"))
    zip.file(`ppt/diagrams/data${n}.xml`, data)
    zip.file(`ppt/diagrams/drawing${n}.xml`, drawing)
    zip.file(`ppt/diagrams/layout${n}.xml`, `${XML}<dgm:layoutDef ${NS} uniqueId="urn:microsoft.com/office/officeart/2005/8/layout/default">`
        + "<dgm:title val=\"\"/><dgm:desc val=\"\"/><dgm:catLst><dgm:cat type=\"list\" pri=\"400\"/></dgm:catLst>"
        + "<dgm:layoutNode name=\"diagram\"/></dgm:layoutDef>")
    zip.file(`ppt/diagrams/quickStyle${n}.xml`, `${XML}<dgm:styleDef ${NS} uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1">`
        + "<dgm:title val=\"\"/><dgm:desc val=\"\"/></dgm:styleDef>")
    zip.file(`ppt/diagrams/colors${n}.xml`, `${XML}<dgm:colorsDef ${NS} uniqueId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2">`
        + "<dgm:title val=\"\"/><dgm:desc val=\"\"/></dgm:colorsDef>")
    const ct = await (zip.file("[Content_Types].xml") as JSZip.JSZipObject).async("string")
    zip.file("[Content_Types].xml", ct.replace("</Types>", [ "data", "layout", "quickStyle", "colors", "drawing" ]
        .map((k) => `<Override PartName="/ppt/diagrams/${k}${n}.xml" ContentType="${TYPES[k] ?? ""}"/>`).join("") + "</Types>"))
    const relsPart = `ppt/slides/_rels/${path.posix.basename(part)}.rels`
    const rels = await (zip.file(relsPart) as JSZip.JSZipObject).async("string")
    zip.file(relsPart, rels.replace("</Relationships>", [
        `<Relationship Id="${rid("data")}" Type="${REL}/diagramData" Target="../diagrams/data${n}.xml"/>`,
        `<Relationship Id="${rid("layout")}" Type="${REL}/diagramLayout" Target="../diagrams/layout${n}.xml"/>`,
        `<Relationship Id="${rid("qs")}" Type="${REL}/diagramQuickStyle" Target="../diagrams/quickStyle${n}.xml"/>`,
        `<Relationship Id="${rid("colors")}" Type="${REL}/diagramColors" Target="../diagrams/colors${n}.xml"/>`,
        `<Relationship Id="${rid("drawing")}" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" `
            + `Target="../diagrams/drawing${n}.xml"/>` ].join("") + "</Relationships>"))
    const slide = await (zip.file(part) as JSZip.JSZipObject).async("string")
    const ids = [ ...slide.matchAll(/<p:cNvPr id="(\d+)"/g) ].map((m) => Number(m[1]))
    const frame = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${Math.max(1, ...ids) + 1}" name="${name}"/><p:cNvGraphicFramePr/><p:nvPr/>`
        + "</p:nvGraphicFramePr><p:xfrm><a:off x=\"914400\" y=\"1828800\"/><a:ext cx=\"8000000\" cy=\"2000000\"/></p:xfrm><a:graphic>"
        + "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/diagram\">"
        + `<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="${rid("data")}" r:lo="${rid("layout")}" `
        + `r:qs="${rid("qs")}" r:cs="${rid("colors")}"/></a:graphicData></a:graphic></p:graphicFrame>`
    zip.file(part, slide.replace("</p:spTree>", `${frame}</p:spTree>`))
    writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
}
