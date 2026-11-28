/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Unit: text written into a shape never vanishes silently -- a shape
**  without a text body gets one, a picture or graphic frame fails with
**  E_ENGINE (the planner rejects that before).
*/

import { describe, expect, it } from "vitest"
import type { Element } from "@xmldom/xmldom"
import { setShapeText } from "../../src/engine/text.js"
import { elements, firstElement, parseXml } from "../../src/engine/xml.js"

const NS = "xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" "
    + "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\""

describe("setShapeText", () => {
    it("gives a shape without a text body one, before its extensions", () => {
        const doc = parseXml(`<p:sp ${NS}><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>`
            + "<p:style/><p:extLst/></p:sp>")
        const sp = doc.documentElement as Element
        setShapeText(sp, "Hello", false, "en-US")
        expect(elements(doc, "a:t").map((t) => t.textContent)).toEqual([ "Hello" ])
        const names: string[] = []
        for (let n = sp.firstChild; n !== null; n = n.nextSibling)
            names.push(n.nodeName)
        expect(names).toEqual([ "p:nvSpPr", "p:spPr", "p:style", "p:txBody", "p:extLst" ])
    })

    it("fails with E_ENGINE on a picture", () => {
        const doc = parseXml(`<p:pic ${NS}><p:nvPicPr><p:cNvPr id="3" name="Photo"/><p:cNvPicPr/><p:nvPr><p:ph idx="1"/></p:nvPr>`
            + "</p:nvPicPr><p:blipFill/><p:spPr/></p:pic>")
        expect(() => setShapeText(doc.documentElement as Element, "lost", false, "en-US"))
            .toThrow(expect.objectContaining({ code: "E_ENGINE" }) as Error)
        expect(firstElement(doc, "p:txBody")).toBeNull()
    })
})
