/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Integration: table styles and their options, columns and cell formats
**  -- el.add and el.set `style` (a built-in style by name or GUID, a style
**  of the deck's ppt/tableStyles.xml) written as `a:tableStyleId` without
**  pptc's own header and border format, `banding` as the `a:tblPr`
**  attributes, `addCols`/`removeCols` in the format and width of the
**  neighbouring column (the frame follows, merges across them fail),
**  cell fills, colours, bold and alignment (text on a new fill by
**  contrast), the same on a table planned in the document, the row
**  banding of a table banded by its own fills kept after row changes,
**  and state reading it all back; other slides keep their bytes.
*/

import { describe, expect, it } from "vitest"
import { readFileSync, writeFileSync } from "node:fs"
import JSZip from "jszip"
import type { Element } from "@xmldom/xmldom"
import { elements, firstElement } from "../../src/engine/xml.js"
import { BUILTIN_TABLE_STYLES, resolveTableStyle, tableStyleName } from "../../src/core/table-styles.js"
import type { ShapeInfo } from "../../src/core/model.js"
import { apply, applyResult, failure, freshDeck, shapeNamed, slideDoc, stateOf } from "../util/elements.js"

/**  the GUID of Medium Style 2 - Accent 1, PowerPoint's default  */
const MEDIUM2 = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"

/**  a custom style of a deck  */
const OWN = "{11111111-2222-3333-4444-555555555555}"

/**  a deck with one slide (title only) and the given elements on it  */
const deckWith = async (name: string, elementsOf: unknown[]): Promise<string> => {
    const deck = await freshDeck(name)
    await apply(deck, [
        { op: "slide.add", layout: "Title Only", ref: "s", placeholders: { title: { text: "Tabelle" } } },
        { op: "el.add", slide: "$s", elements: elementsOf }
    ])
    return deck
}

/**  a table shape as state reads it, by its name prefix  */
const tableOf = async (deck: string, name: string, slide = 0): Promise<ShapeInfo> =>
    (await stateOf(deck)).slides[slide]?.shapes.find((sh) => sh.name.startsWith(`${name}-`) || sh.name === name) as ShapeInfo

/**  the table element of a shape  */
const tbl = async (deck: string, name: string, slide = 0): Promise<Element> =>
    firstElement(shapeNamed(await slideDoc(deck, slide), name), "a:tbl") as Element

/**  the direct children of an element with a tag  */
const direct = (parent: Element | null, tag: string): Element[] =>
    parent === null ? [] : elements(parent, tag).filter((el) => el.parentNode === parent)

/**  the cells of a row  */
const cellsOf = (tr: Element): Element[] => direct(tr, "a:tc")

/**  the rows of a table  */
const rowsOf = (table: Element): Element[] => direct(table, "a:tr")

/**  the fill color of a cell (srgb or scheme value), null without one  */
const cellFill = (tc: Element): string | null => {
    const solid = direct(firstElement(tc, "a:tcPr"), "a:solidFill")[0] ?? null
    return solid === null ? null : (firstElement(solid, "a:srgbClr") ?? firstElement(solid, "a:schemeClr"))?.getAttribute("val") ?? "?"
}

/**  the color of the first run of a cell, null without one  */
const runColor = (tc: Element): string | null => {
    const solid = direct(firstElement(tc, "a:rPr"), "a:solidFill")[0] ?? null
    return solid === null ? null : (firstElement(solid, "a:srgbClr") ?? firstElement(solid, "a:schemeClr"))?.getAttribute("val") ?? "?"
}

/**  the widths of the grid columns  */
const gridWidths = (table: Element): number[] => elements(table, "a:gridCol").map((g) => Number(g.getAttribute("w")))

/**  the frame width of a shape in EMU  */
const frameCx = async (deck: string, name: string): Promise<number> =>
    Number(firstElement(firstElement(shapeNamed(await slideDoc(deck, 0), name), "p:xfrm") as Element, "a:ext")?.getAttribute("cx"))

describe("built-in table styles", () => {
    it("ships the 74 built-in styles with unique names and GUIDs", () => {
        expect(BUILTIN_TABLE_STYLES).toHaveLength(74)
        expect(new Set(BUILTIN_TABLE_STYLES.map(([ n ]) => n)).size).toBe(74)
        expect(new Set(BUILTIN_TABLE_STYLES.map(([ , id ]) => id)).size).toBe(74)
        expect(resolveTableStyle("Medium Style 2 - Accent 1", [])).toBe(MEDIUM2)
        expect(resolveTableStyle("  medium style 2 -  accent 1 ", [])).toBe(MEDIUM2)
        expect(resolveTableStyle("Table Grid", [])).toBe("{5940675A-B579-460E-94D1-54222C63F5DA}")
        expect(resolveTableStyle("{5c22544a-7ee6-4342-b048-85bdc9fd1c3a}", [])).toBe(MEDIUM2)
        expect(resolveTableStyle("{00000000-0000-0000-0000-000000000000}", [])).toBeNull()
        expect(resolveTableStyle("Medium Style 9", [])).toBeNull()
        expect(tableStyleName(MEDIUM2, [])).toBe("Medium Style 2 - Accent 1")
        expect(tableStyleName(OWN, [ { id: OWN, name: "Firma" } ])).toBe("Firma")
    })
})

describe("el.add table style and banding", () => {
    it("writes the style by name without pptc's header and border format; state reads it back", async () => {
        const deck = await deckWith("table-style-add.pptx", [
            { type: "table", name: "Styled", frame: { x: 0.5, y: 1.5, w: 6 }, style: "Medium Style 2 - Accent 1",
                data: { headers: [ "A", "B" ], rows: [ [ "1", "2" ], [ "3", { text: "4", fill: "1F1F1F" } ] ] } },
            { type: "table", name: "Plain", frame: { x: 0.5, y: 4, w: 6 },
                data: { headers: [ "A", "B" ], rows: [ [ "1", "2" ] ] } }
        ])
        const styled = await tbl(deck, "Styled")
        const tblPr = direct(styled, "a:tblPr")[0] as Element
        expect(firstElement(tblPr, "a:tableStyleId")?.textContent).toBe(MEDIUM2)
        expect([ tblPr.getAttribute("firstRow"), tblPr.getAttribute("bandRow") ]).toEqual([ "1", "1" ])

        /*  no hard-coded header fill, bold or white, no cell borders; the
            explicit cell fill stays with its contrasting text  */
        const [ header, , body2 ] = rowsOf(styled) as [ Element, Element, Element ]
        expect(cellsOf(header).map(cellFill)).toEqual([ null, null ])
        expect(elements(header, "a:rPr").map((r) => r.getAttribute("b"))).toEqual([ null, null ])
        expect(cellsOf(header).map(runColor)).toEqual([ null, null ])
        expect([ "a:lnL", "a:lnR", "a:lnT", "a:lnB" ].flatMap((t) => elements(styled, t))).toHaveLength(0)
        expect([ cellFill(cellsOf(body2)[1] as Element), runColor(cellsOf(body2)[1] as Element) ]).toEqual([ "1F1F1F", "lt1" ])

        /*  a table without a style keeps pptc's format  */
        const plain = await tbl(deck, "Plain")
        expect(firstElement(plain, "a:tableStyleId")).toBeNull()
        expect(cellFill(cellsOf(rowsOf(plain)[0] as Element)[0] as Element)).toBe("333333")
        expect(direct(plain, "a:tblPr")[0]?.getAttribute("bandRow")).toBeNull()

        const shape = await tableOf(deck, "Styled")
        expect([ shape.style, shape.banding, shape.headerRow ]).toEqual([ "Medium Style 2 - Accent 1", { firstRow: true, bandRow: true }, true ])
        expect(shape.cellFills).toEqual([ { row: 2, col: 1, fill: "1F1F1F" } ])
        expect((await tableOf(deck, "Plain")).style).toBeUndefined()
    })

    it("takes a GUID, explicit banding and explicit header colours", async () => {
        const deck = await deckWith("table-style-guid.pptx", [
            { type: "table", name: "Guid", frame: { x: 0.5, y: 1.5, w: 6 }, style: "{3c2ffa5d-87b4-456a-9821-1d502468cf0f}",
                banding: { bandRow: false, firstCol: true, lastRow: true }, data: { headers: [ "A", "B" ],
                    style: { headerBg: "accent2", border: "C0C0C0" }, rows: [ [ "1", "2" ], [ "Summe", "3" ] ] } }
        ])
        const table = await tbl(deck, "Guid")
        expect(firstElement(table, "a:tableStyleId")?.textContent).toBe("{3C2FFA5D-87B4-456A-9821-1D502468CF0F}")
        expect(cellFill(cellsOf(rowsOf(table)[0] as Element)[0] as Element)).toBe("accent2")
        expect(elements(table, "a:lnL").length).toBeGreaterThan(0)
        const shape = await tableOf(deck, "Guid")
        expect([ shape.style, shape.banding ]).toEqual([ "Themed Style 1 - Accent 1", { firstRow: true, lastRow: true, firstCol: true } ])
    })

    it("takes a style the deck defines by name; state lists the deck's styles", async () => {
        const deck = await freshDeck("table-style-own.pptx")
        const zip = await JSZip.loadAsync(readFileSync(deck))
        zip.file("ppt/tableStyles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${MEDIUM2}"><a:tblStyle styleId="${OWN}" styleName="Firma Tabelle"><a:wholeTbl><a:tcTxStyle><a:schemeClr val="dk1"/></a:tcTxStyle><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:schemeClr val="lt2"/></a:solidFill></a:fill></a:tcStyle></a:wholeTbl></a:tblStyle></a:tblStyleLst>`)
        writeFileSync(deck, await zip.generateAsync({ type: "nodebuffer" }))
        await apply(deck, [
            { op: "slide.add", layout: "Title Only", ref: "s", placeholders: { title: { text: "Eigen" } } },
            { op: "el.add", slide: "$s", elements: [ { type: "table", name: "Own", frame: { x: 0.5, y: 1.5, w: 6 }, style: "firma tabelle",
                data: { rows: [ [ "1", "2" ] ] } } ] }
        ])
        expect(firstElement(await tbl(deck, "Own"), "a:tableStyleId")?.textContent).toBe(OWN)
        const state = await stateOf(deck)
        expect([ state.tableStyles, state.defaultTableStyle ]).toEqual([ [ { id: OWN, name: "Firma Tabelle" } ], MEDIUM2 ])
        expect((await tableOf(deck, "Own")).style).toBe("Firma Tabelle")
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: "Own", style: "Fremd" } ])).toBe("E_SCHEMA")
    })

    it("rejects an unknown style or GUID with E_SCHEMA and writes nothing", async () => {
        const deck = await deckWith("table-style-unknown.pptx", [
            { type: "table", name: "T", frame: { x: 0.5, y: 1.5, w: 6 }, data: { rows: [ [ "1", "2" ] ] } },
            { type: "textbox", name: "Box", frame: { x: 0.5, y: 4, w: 3, h: 1 }, text: "x" }
        ])
        const before = readFileSync(deck)
        const table = (style: string): unknown => ({ op: "el.add", slide: "0", elements: [ { type: "table", frame: { x: 7, y: 1.5, w: 3 },
            style, data: { rows: [ [ "1" ] ] } } ] })
        expect(await failure(deck, [ table("Medium Style 9 - Accent 1") ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ table("{00000000-0000-0000-0000-000000000000}") ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: "T", style: "Nope" } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: "Box", style: "Light Style 1" } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: "Box", banding: { bandRow: true } } ])).toBe("E_SCHEMA")
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: "T", banding: {} } ])).toBe("E_SCHEMA")
        expect(readFileSync(deck).equals(before)).toBe(true)
    })
})

describe("el.set table style and banding", () => {
    it("styles an existing table: the cells' own fills, borders, colours and bold go; banding round-trips", async () => {
        const deck = await deckWith("table-style-set.pptx", [
            { type: "table", name: "T", frame: { x: 0.5, y: 1.5, w: 6 },
                data: { headers: [ "A", "B" ], style: { altRowBg: "DDDDDD" }, rows: [ [ "1", "2" ], [ "3", "4" ] ] } }
        ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", style: "Light Style 2 - Accent 3", banding: { bandRow: true, firstCol: true } } ])
        const table = await tbl(deck, "T")
        expect(firstElement(table, "a:tableStyleId")?.textContent).toBe("{F2DE63D5-997A-4646-A377-4702673A728D}")
        expect(rowsOf(table).flatMap(cellsOf).map(cellFill).filter((f) => f !== null)).toEqual([])
        expect(rowsOf(table).flatMap(cellsOf).map(runColor).filter((c) => c !== null)).toEqual([])
        expect(elements(table, "a:rPr").map((r) => r.getAttribute("b")).filter((b) => b !== null)).toEqual([])
        expect(elements(table, "a:lnL")).toHaveLength(0)
        let shape = await tableOf(deck, "T")
        expect([ shape.style, shape.banding, shape.table ]).toEqual([ "Light Style 2 - Accent 3",
            { firstRow: true, firstCol: true, bandRow: true }, [ [ "A", "B" ], [ "1", "2" ], [ "3", "4" ] ] ])

        /*  only the given flags change; firstRow off: the first row is a body row  */
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", banding: { firstCol: false, lastCol: true, firstRow: false } } ])
        shape = await tableOf(deck, "T")
        expect([ shape.banding, shape.headerRow ]).toEqual([ { lastCol: true, bandRow: true }, undefined ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", addRows: { at: 0, rows: [ [ "x", "y" ] ] } } ])
        expect((await tableOf(deck, "T")).table?.[0]).toEqual([ "x", "y" ])
        expect(await failure(deck, [ { op: "el.set", slide: "0", name: "T", banding: { firstRow: true } },
            { op: "el.set", slide: "0", name: "T", addRows: { at: 0, rows: [ [ "x", "y" ] ] } } ])).toBe("E_SCHEMA")
    })

    it("keeps a highlight given with the style in the same op (cells after the style)", async () => {
        const deck = await deckWith("table-style-cells.pptx", [
            { type: "table", name: "T", frame: { x: 0.5, y: 1.5, w: 6 }, data: { headers: [ "A", "B" ], rows: [ [ "1", "2" ] ] } }
        ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", style: "Medium Style 4", cells: [ { row: 1, col: 1, fill: "accent2" } ] } ])
        const table = await tbl(deck, "T")
        expect(rowsOf(table).flatMap(cellsOf).map(cellFill)).toEqual([ null, null, null, "accent2" ])
    })
})

describe("el.set table columns", () => {
    const columns = async (name: string): Promise<string> => deckWith(name, [
        { type: "table", name: "T", frame: { x: 0.5, y: 1.5, w: 6 }, colWidths: [ 1, 2, 3 ],
            data: { headers: [ "A", "B", "C" ], rows: [ [ { text: "a1", fill: "DDEEFF", bold: true }, "b1", "c1" ],
                [ { text: "a2", fill: "DDEEFF" }, "b2", "c2" ] ] } }
    ])

    it("adds columns in the format and width of the left neighbour; the frame widens", async () => {
        const deck = await columns("table-cols-add.pptx")
        const before = gridWidths(await tbl(deck, "T"))
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", addCols: { at: 1, cols: [ [ "N", "n1", 5 ] ] } } ])
        const table = await tbl(deck, "T")
        const widths = gridWidths(table)
        expect(widths).toEqual([ before[0], before[0], before[1], before[2] ])
        expect(await frameCx(deck, "T")).toBe(widths.reduce((a, b) => a + b, 0))
        const shape = await tableOf(deck, "T")
        expect(shape.table).toEqual([ [ "A", "N", "B", "C" ], [ "a1", "n1", "b1", "c1" ], [ "a2", "5", "b2", "c2" ] ])
        const row1 = rowsOf(table)[1] as Element
        expect([ cellFill(cellsOf(row1)[1] as Element), firstElement(cellsOf(row1)[1] as Element, "a:rPr")?.getAttribute("b") ])
            .toEqual([ "DDEEFF", "1" ])
        expect(cellFill(cellsOf(rowsOf(table)[0] as Element)[1] as Element)).toBe("333333")

        /*  at 0 the first column is the model; count adds empty columns  */
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", addCols: { at: 0, count: 2 } } ])
        const after = await tableOf(deck, "T")
        expect(after.table?.map((r) => r.slice(0, 3))).toEqual([ [ "", "", "A" ], [ "", "", "a1" ], [ "", "", "a2" ] ])
        expect(after.colWidths).toHaveLength(6)
    })

    it("removes columns; the frame narrows by their width; removal, addition and cells compose in order", async () => {
        const deck = await columns("table-cols-rm.pptx")
        const before = gridWidths(await tbl(deck, "T"))
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", removeCols: [ 0, 2 ] } ])
        const table = await tbl(deck, "T")
        expect(gridWidths(table)).toEqual([ before[1] ])
        expect(await frameCx(deck, "T")).toBe(before[1])
        expect((await tableOf(deck, "T")).table).toEqual([ [ "B" ], [ "b1" ], [ "b2" ] ])

        await apply(deck, [ { op: "el.set", slide: "0", name: "T", removeRows: [ 2 ], addRows: { rows: [ [ "z" ] ] },
            addCols: { cols: [ [ "C", "c", "zc" ] ] }, cells: [ { row: 2, col: 1, text: "ZC" } ] } ])
        expect((await tableOf(deck, "T")).table).toEqual([ [ "B", "C" ], [ "b1", "c" ], [ "z", "ZC" ] ])
    })

    it("rejects merges across touched columns, wrong counts and positions; nothing is written", async () => {
        const deck = await deckWith("table-cols-merge.pptx", [
            { type: "table", name: "M", frame: { x: 0.5, y: 1.5, w: 6 },
                data: { rows: [ [ { text: "wide", colspan: 2 }, "c" ], [ { text: "tall", rowspan: 2 }, "b", "c" ], [ "b", "c" ] ] } }
        ])
        const before = readFileSync(deck)
        const cases: Record<string, unknown>[] = [
            { removeCols: [ 0 ] },
            { removeCols: [ 1 ] },
            { removeCols: [ 3 ] },
            { removeCols: [ 0, 1, 2 ] },
            { addCols: { at: 1, count: 1 } },
            { addCols: { at: 4, count: 1 } },
            { addCols: { cols: [ [ "x", "y" ] ] } },
            { addCols: { count: 1, cols: [ [ "x", "y", "z" ] ] } },
            { addCols: {} },
            { cells: [ { row: 0, col: 1, fill: "FF0000" } ] },
            { cells: [ { row: 0, col: 0 } ] },
            { cells: [ { row: 0, col: 0, transparency: 50 } ] }
        ]
        for (const set of cases)
            expect(await failure(deck, [ { op: "el.set", slide: "0", name: "M", ...set } ]), JSON.stringify(set)).toBe("E_SCHEMA")
        expect(readFileSync(deck).equals(before)).toBe(true)

        /*  a column only a vertical merge covers goes with it; a column
            at the edge of the horizontal merge comes  */
        await apply(deck, [ { op: "el.set", slide: "0", name: "M", addCols: { at: 2, cols: [ [ "n", "n", "n" ] ] } } ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "M", removeCols: [ 3 ] } ])
        const shape = await tableOf(deck, "M")
        expect(shape.table).toEqual([ [ "wide", "", "n" ], [ "tall", "b", "n" ], [ "", "b", "n" ] ])
        expect(shape.merges).toEqual([ { row: 0, col: 0, rowspan: 1, colspan: 2 }, { row: 1, col: 0, rowspan: 2, colspan: 1 } ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "M", removeRows: [ 0 ] }, { op: "el.set", slide: "0", name: "M", removeCols: [ 0 ] } ])
        expect((await tableOf(deck, "M")).table).toEqual([ [ "b", "n" ], [ "b", "n" ] ])
    })

    it("does not count text.replace matches in a column an earlier op removed", async () => {
        const deck = await columns("table-cols-replace.pptx")
        const result = await applyResult(deck, [ { op: "el.set", slide: "0", name: "T", removeCols: [ 1 ] },
            { op: "text.replace", find: "b1", replace: "x" } ]) as unknown as { result: { replacements: { count: number }[] } }
        expect(result.result.replacements[0]?.count).toBe(0)
        expect((await tableOf(deck, "T")).table).toEqual([ [ "A", "C" ], [ "a1", "c1" ], [ "a2", "c2" ] ])
    })
})

describe("el.set table cell formats", () => {
    it("fills, colours, bolds and aligns cells; text on a new fill contrasts with it", async () => {
        const deck = await deckWith("table-cell-format.pptx", [
            { type: "table", name: "T", frame: { x: 0.5, y: 1.5, w: 6 }, data: { headers: [ "A", "B" ], rows: [ [ "1", "2" ], [ "3", "4" ] ] } }
        ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", cells: [
            { row: 1, col: 0, fill: "1F1F1F" },
            { row: 1, col: 1, fill: "FFF2CC", text: "neu" },
            { row: 2, col: 0, fill: "accent1", transparency: 40, color: "C00000" },
            { row: 2, col: 1, bold: true, align: "right" } ] } ])
        const rows = rowsOf(await tbl(deck, "T"))
        const [ c10, c11 ] = cellsOf(rows[1] as Element) as [ Element, Element ]
        const [ c20, c21 ] = cellsOf(rows[2] as Element) as [ Element, Element ]
        expect([ cellFill(c10), runColor(c10) ]).toEqual([ "1F1F1F", "lt1" ])
        expect([ cellFill(c11), runColor(c11) ]).toEqual([ "FFF2CC", "dk1" ])
        expect([ cellFill(c20), runColor(c20), firstElement(c20, "a:alpha")?.getAttribute("val") ]).toEqual([ "accent1", "C00000", "60000" ])
        expect([ cellFill(c21), firstElement(c21, "a:rPr")?.getAttribute("b"), firstElement(c21, "a:pPr")?.getAttribute("algn") ])
            .toEqual([ null, "1", "r" ])
        const shape = await tableOf(deck, "T")
        expect(shape.table?.[1]).toEqual([ "1", "neu" ])
        expect(shape.cellFills?.filter((c) => c.row > 0)).toEqual([ { row: 1, col: 0, fill: "1F1F1F" }, { row: 1, col: 1, fill: "FFF2CC" },
            { row: 2, col: 0, fill: expect.stringMatching(/^[0-9A-F]{6}$/) as unknown as string, transparency: 40 } ])
    })
})

describe("el.set on a table planned in the same document", () => {
    it("patches style, banding, columns and cell formats into the el.add", async () => {
        const deck = await deckWith("table-planned.pptx", [ { type: "textbox", name: "Box", frame: { x: 9, y: 6, w: 2, h: 0.5 }, text: "x" } ])
        await apply(deck, [
            { op: "el.add", slide: "0", elements: [ { type: "table", name: "P", frame: { x: 0.5, y: 1.5, w: 6 }, colWidths: [ 1, 2 ],
                colAlign: [ "left", "right" ], data: { headers: [ "A", "B" ], rows: [ [ { text: "a", fill: "DDEEFF" }, "b" ], [ "c", "d" ] ] } } ] },
            { op: "el.set", slide: "0", name: "P", style: "Light Style 1 - Accent 2", banding: { bandCol: true },
                addCols: { at: 1, cols: [ [ "N", "n", 1 ] ] }, cells: [ { row: 2, col: 2, fill: "222222" } ] },
            { op: "el.set", slide: "0", name: "P", removeCols: [ 0 ] }
        ])
        const table = await tbl(deck, "P")
        const tblPr = direct(table, "a:tblPr")[0] as Element
        expect(firstElement(tblPr, "a:tableStyleId")?.textContent).toBe("{0E3FDE45-AF77-4B5C-9715-49D594BDF05E}")
        expect([ "firstRow", "bandRow", "bandCol" ].map((a) => tblPr.getAttribute(a))).toEqual([ "1", "1", "1" ])
        const shape = await tableOf(deck, "P")
        expect(shape.table).toEqual([ [ "N", "B" ], [ "n", "b" ], [ "1", "d" ] ])

        /*  the new column took the neighbour's width (1 of 1:2 of 6"), the frame its sum  */
        expect(shape.colWidths?.map((w) => Math.round(w * 100) / 100)).toEqual([ 2, 4 ])
        expect(shape.frame?.w).toBeCloseTo(6, 2)
        const rows = rowsOf(table)
        expect(cellFill(cellsOf(rows[1] as Element)[0] as Element)).toBe("DDEEFF")
        expect([ cellFill(cellsOf(rows[2] as Element)[1] as Element), runColor(cellsOf(rows[2] as Element)[1] as Element) ]).toEqual([ "222222", "lt1" ])
        expect(firstElement(cellsOf(rows[1] as Element)[1] as Element, "a:pPr")?.getAttribute("algn")).toBe("r")
    })

    it("checks merges and counts of the planned grid", async () => {
        const deck = await deckWith("table-planned-merge.pptx", [ { type: "textbox", name: "Box", frame: { x: 9, y: 6, w: 2, h: 0.5 }, text: "x" } ])
        const add = { op: "el.add", slide: "0", elements: [ { type: "table", name: "P", frame: { x: 0.5, y: 1.5, w: 6 },
            data: { rows: [ [ { text: "w", colspan: 2 }, "c" ], [ "a", "b", "c" ] ] } } ] }
        for (const set of [ { removeCols: [ 1 ] }, { addCols: { at: 1, count: 1 } }, { addCols: { cols: [ [ "x" ] ] } }, { removeCols: [ 0, 1, 2 ] } ])
            expect(await failure(deck, [ add, { op: "el.set", slide: "0", name: "P", ...set } ]), JSON.stringify(set)).toBe("E_SCHEMA")
        await apply(deck, [ add, { op: "el.set", slide: "0", name: "P", removeCols: [ 2 ], addCols: { at: 2, cols: [ [ "n", "m" ] ] } } ])
        expect((await tableOf(deck, "P")).table).toEqual([ [ "w", "", "n" ], [ "a", "b", "m" ] ])
    })
})

describe("row banding after row changes", () => {
    it("bands rows again when the table's own fills band them (el.add altRowBg)", async () => {
        const deck = await deckWith("table-reband.pptx", [
            { type: "table", name: "T", frame: { x: 0.5, y: 1.5, w: 6 }, data: { headers: [ "A", "B" ], style: { altRowBg: "333333" },
                rows: [ [ "1", "1" ], [ "2", "2" ], [ "3", "3" ], [ "4", "4" ] ] } }
        ])
        const pattern = async (): Promise<(string | null)[][]> =>
            rowsOf(await tbl(deck, "T")).slice(1).map((tr) => [ cellFill(cellsOf(tr)[0] as Element), runColor(cellsOf(tr)[0] as Element) ])
        const banded = (n: number): (string | null)[][] => [ ...Array(n).keys() ].map((i) => i % 2 === 0 ? [ null, null ] : [ "333333", "lt1" ])
        expect(await pattern()).toEqual(banded(4))
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", addRows: { at: 2, rows: [ [ "x", "x" ] ] } } ])
        expect(await pattern()).toEqual(banded(5))
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", removeRows: [ 1 ] } ])
        expect(await pattern()).toEqual(banded(4))
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", addRows: { rows: [ [ "y", "y" ], [ "z", "z" ] ] } } ])
        expect(await pattern()).toEqual(banded(6))
        expect((await tableOf(deck, "T")).table?.map((r) => r[0])).toEqual([ "A", "x", "2", "3", "4", "y", "z" ])
    })

    it("leaves a table banded by its style (bandRow) and an unbanded one as they are", async () => {
        const deck = await deckWith("table-reband-style.pptx", [
            { type: "table", name: "S", frame: { x: 0.5, y: 1.5, w: 6 }, style: "Medium Style 2 - Accent 1",
                data: { headers: [ "A" ], rows: [ [ "1" ], [ "2" ], [ "3" ] ] } },
            { type: "table", name: "U", frame: { x: 7, y: 1.5, w: 3 },
                data: { rows: [ [ { text: "1", fill: "FF0000" } ], [ "2" ], [ "3" ] ] } }
        ])
        await apply(deck, [ { op: "el.set", slide: "0", name: "S", addRows: { at: 2, rows: [ [ "x" ] ] } },
            { op: "el.set", slide: "0", name: "U", addRows: { rows: [ [ "x" ] ] } } ])
        expect(rowsOf(await tbl(deck, "S")).flatMap(cellsOf).map(cellFill)).toEqual([ null, null, null, null, null ])
        expect(rowsOf(await tbl(deck, "U")).flatMap(cellsOf).map(cellFill)).toEqual([ "FF0000", null, null, null ])
    })
})

describe("untouched slides", () => {
    it("keep their bytes when a table on another slide changes", async () => {
        const deck = await deckWith("table-style-bytes.pptx", [
            { type: "table", name: "T", frame: { x: 0.5, y: 1.5, w: 6 }, data: { headers: [ "A", "B" ], rows: [ [ "1", "2" ] ] } }
        ])
        await apply(deck, [ { op: "slide.add", layout: "Title Only", placeholders: { title: { text: "Zwei" } } },
            { op: "el.add", slide: "1", elements: [ { type: "table", name: "T", frame: { x: 0.5, y: 1.5, w: 6 },
                data: { rows: [ [ "1", "2" ] ] } } ] } ])
        const parts = async (): Promise<Map<string, string>> => {
            const zip = await JSZip.loadAsync(readFileSync(deck))
            const state = await stateOf(deck)
            const part = state.slides[1]?.part as string
            const out = new Map<string, string>()
            for (const name of [ part, part.replace("slides/", "slides/_rels/") + ".rels" ])
                out.set(name, await zip.file(name)?.async("string") ?? "")
            return out
        }
        const before = await parts()
        await apply(deck, [ { op: "el.set", slide: "0", name: "T", style: "Dark Style 1", banding: { bandCol: true },
            addCols: { count: 1 }, removeCols: [ 0 ], cells: [ { row: 1, col: 0, fill: "accent3", bold: true } ] } ])
        expect(await parts()).toEqual(before)
    })
})
