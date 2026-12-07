/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/inplace/edits: the in-place changes of existing elements on one
**  slide DOM -- el.set (text with the kept format, frame, fill, border,
**  font color, alt text and title, the image of a picture, a table's cells
**  (text and format), rows, columns, style and style options; a chart's
**  data: inplace/chart-data) and text.replace on the
**  content the slide carried before the apply (shapes, placeholders,
**  table cells, notes; never fields).
*/

import { readFileSync } from "node:fs"
import path from "node:path"
import type { Document, Element } from "@xmldom/xmldom"
import { PptcError } from "../../infra/errors.js"
import { inchToEmu } from "../../core/model.js"
import { elementKey, keyPath, type PlannedEdit, type PlannedReplace } from "../../core/ops/registry.js"
import { focusPoint, type RichText, type SchemeColor } from "../../schema/payloads.js"
import { contrastSlot, ooxmlDash } from "../elements.js"
import { setEffects, setLineFill, setRadius, setShapeFill } from "../effects.js"
import { digestBytes } from "../guard.js"
import { fitImage, imageSize, type ImageFit, type ImageSize, type SrcRect } from "../image-size.js"
import { REL } from "../parts.js"
import { replaceInBody, setBodyText, setClickLink, setColumns, setShapeText, textBodyOf, type ListStyle } from "../text.js"
import { NS_A, NS_R, childrenOf, colorElement, elements, firstElement, relRefs } from "../xml.js"
import type { Package } from "./package.js"

/**  DrawingML fill elements (one of them per fill slot)  */
const FILLS = [ "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill" ]

/**  the namespace of the SVG picture extension  */
const NS_ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"

/**  the URI of the SVG picture extension  */
const SVG_EXT = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"

/**  insert a child before the first direct child named in `followers`
     (schema order), at the end when there is none  */
const insertOrdered = (parent: Element, child: Element, followers: string[]): void => {
    parent.insertBefore(child, childrenOf(parent, followers)[0] ?? null)
}

/**  a direct child, created in schema order when missing  */
const ensureChild = (parent: Element, name: string, followers: string[]): Element => {
    const found = childrenOf(parent, [ name ])[0]
    if (found !== undefined)
        return found
    const el = (parent.ownerDocument as Document).createElementNS(NS_A, name)
    insertOrdered(parent, el, followers)
    return el
}

/**  replace the fill of a property element by a solid color  */
const setSolidFill = (props: Element, color: string, followers: string[]): void => {
    for (const old of childrenOf(props, FILLS))
        props.removeChild(old)
    const fill = (props.ownerDocument as Document).createElementNS(NS_A, "a:solidFill")
    fill.appendChild(colorElement(props.ownerDocument as Document, color))
    insertOrdered(props, fill, followers)
}

/**  DrawingML color elements (one of them per color)  */
const COLORS = [ "a:scrgbClr", "a:srgbClr", "a:hslClr", "a:sysClr", "a:schemeClr", "a:prstClr" ]

/**  set the transparency of a color in percent: its `a:alpha` (none at 0)  */
const setAlpha = (color: Element | null, transparency: number): void => {
    if (color === null)
        return
    for (const old of childrenOf(color, [ "a:alpha" ]))
        color.removeChild(old)
    if (transparency <= 0)
        return
    const alpha = (color.ownerDocument as Document).createElementNS(NS_A, "a:alpha")
    alpha.setAttribute("val", String(Math.round((100 - transparency) * 1000)))
    color.appendChild(alpha)
}

/**  the shape properties of an element (`p:spPr`, a group's `p:grpSpPr`)  */
const shapeProps = (shape: Element): Element | null =>
    childrenOf(shape, [ "p:spPr", "p:grpSpPr" ])[0] ?? null

/**  the transform of an element: `p:xfrm` of a graphic frame, else the
     `a:xfrm` of its shape properties  */
export const transformOf = (shape: Element): Element | null =>
    shape.nodeName === "p:graphicFrame" ? childrenOf(shape, [ "p:xfrm" ])[0] ?? null
        : childrenOf(shapeProps(shape), [ "a:xfrm" ])[0] ?? null

/**  the box of a transform in EMU, null when incomplete  */
export const boxOf = (xfrm: Element | null): { x: number, y: number, w: number, h: number } | null => {
    const off = childrenOf(xfrm, [ "a:off" ])[0]
    const ext = childrenOf(xfrm, [ "a:ext" ])[0]
    if (off === undefined || ext === undefined)
        return null
    const box = { x: Number(off.getAttribute("x")), y: Number(off.getAttribute("y")),
        w: Number(ext.getAttribute("cx")), h: Number(ext.getAttribute("cy")) }
    return Object.values(box).every(Number.isFinite) ? box : null
}

/**  the rows of a table and the cells of a row (direct children)  */
const rowsOf = (tbl: Element): Element[] => childrenOf(tbl, [ "a:tr" ])
const cellsOf = (tr: Element): Element[] => childrenOf(tr, [ "a:tc" ])

/**  scale the column widths (`w`) or row heights (`h`) of a table to a
     new total; returns the total written  */
const scaleTable = (tbl: Element, axis: "w" | "h", total: number): number => {
    const items = axis === "w" ? childrenOf(childrenOf(tbl, [ "a:tblGrid" ])[0] ?? null, [ "a:gridCol" ]) : rowsOf(tbl)
    const attr = axis === "w" ? "w" : "h"
    const sizes = items.map((el) => Number(el.getAttribute(attr) ?? "0") || 0)
    const sum = sizes.reduce((a, b) => a + b, 0)
    if (sum <= 0)
        return total
    let written = 0
    items.forEach((el, i) => {
        const size = Math.round((sizes[i] as number) * total / sum)
        el.setAttribute(attr, String(size))
        written += size
    })
    return written
}

/**  the sum of a table's row heights  */
const tableHeight = (tbl: Element): number =>
    rowsOf(tbl).reduce((sum, tr) => sum + (Number(tr.getAttribute("h") ?? "0") || 0), 0)

/**  set the transform of an element: the given keys of the (complete,
     when the element has no transform yet) frame patch, in inches and
     degrees; a table's columns and rows follow its new size  */
export const setFrame = (shape: Element, frame: NonNullable<PlannedEdit["set"]["frame"]>): void => {
    const doc = shape.ownerDocument as Document
    let xfrm = transformOf(shape)
    if (xfrm === null) {
        const props = shapeProps(shape)
        if (props === null)
            throw new PptcError("E_ENGINE", "element without shape properties")
        xfrm = doc.createElementNS(NS_A, "a:xfrm")
        props.insertBefore(xfrm, props.firstChild)
    }
    const off = ensureChild(xfrm, "a:off", [ "a:ext", "a:chOff", "a:chExt" ])
    const ext = ensureChild(xfrm, "a:ext", [ "a:chOff", "a:chExt" ])
    if (frame.x !== undefined)
        off.setAttribute("x", String(inchToEmu(frame.x)))
    if (frame.y !== undefined)
        off.setAttribute("y", String(inchToEmu(frame.y)))
    for (const [ key, attr ] of [ [ "x", "x" ], [ "y", "y" ] ] as const)
        if (!off.hasAttribute(attr))
            off.setAttribute(attr, String(inchToEmu(frame[key] ?? 0)))
    const tbl = firstElement(shape, "a:tbl")
    if (frame.w !== undefined)
        ext.setAttribute("cx", String(tbl === null ? inchToEmu(frame.w) : scaleTable(tbl, "w", inchToEmu(frame.w))))
    if (frame.h !== undefined)
        ext.setAttribute("cy", String(tbl === null ? inchToEmu(frame.h) : scaleTable(tbl, "h", inchToEmu(frame.h))))
    if (frame.rotation !== undefined) {
        const rot = Math.round((((frame.rotation % 360) + 360) % 360) * 60000)
        if (rot === 0)
            xfrm.removeAttribute("rot")
        else
            xfrm.setAttribute("rot", String(rot))
    }
}

/**  the outline of an element, created in schema order when missing  */
const outlineOf = (shape: Element): Element => {
    const props = shapeProps(shape)
    if (props === null)
        throw new PptcError("E_ENGINE", "element without shape properties")
    return ensureChild(props, "a:ln", [ "a:effectLst", "a:effectDag", "a:scene3d", "a:sp3d", "a:extLst" ])
}

/**  the children of `a:rPr` that follow its fill (schema order)  */
const RUN_FILL_FOLLOWERS = [ "a:effectLst", "a:effectDag", "a:highlight", "a:uLnTx", "a:uLn", "a:uFillTx", "a:uFill", "a:latin",
    "a:ea", "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst" ]

/**  the run property elements of a shape's text (runs, fields, paragraph
     ends); a run without properties gets them  */
const runProps = (shape: Element): Element[] =>
    bodyRunProps(childrenOf(shape, [ "p:txBody" ])[0] ?? null)

/**  the run property elements of a text body (runs, fields, paragraph
     ends); a run without properties gets them  */
const bodyRunProps = (txBody: Element | null): Element[] => {
    const out: Element[] = []
    for (const p of childrenOf(txBody, [ "a:p" ])) {
        for (const r of childrenOf(p, [ "a:r", "a:fld" ])) {
            let rPr = childrenOf(r, [ "a:rPr" ])[0]
            if (rPr === undefined) {
                rPr = (r.ownerDocument as Document).createElementNS(NS_A, "a:rPr")
                r.insertBefore(rPr, r.firstChild)
            }
            out.push(rPr)
        }
        out.push(...childrenOf(p, [ "a:endParaRPr" ]))
    }
    return out
}

/**  set the text color of every run of a text body  */
const setRunColor = (txBody: Element | null, color: string): void => {
    for (const rPr of bodyRunProps(txBody))
        setSolidFill(rPr, color, RUN_FILL_FOLLOWERS)
}

/**  set or clear (empty value) an attribute of `p:cNvPr`  */
const setDescription = (shape: Element, attr: "descr" | "title", value: string): void => {
    const cNvPr = firstElement(shape, "p:cNvPr")
    if (cNvPr === null)
        return
    if (value === "")
        cNvPr.removeAttribute(attr)
    else
        cNvPr.setAttribute(attr, value)
}

/**  a cell's text body, created when the cell has none  */
const cellBody = (tc: Element): Element => {
    const found = childrenOf(tc, [ "a:txBody" ])[0]
    if (found !== undefined)
        return found
    const doc = tc.ownerDocument as Document
    const txBody = doc.createElementNS(NS_A, "a:txBody")
    txBody.appendChild(doc.createElementNS(NS_A, "a:bodyPr"))
    txBody.appendChild(doc.createElementNS(NS_A, "a:lstStyle"))
    txBody.appendChild(doc.createElementNS(NS_A, "a:p"))
    tc.insertBefore(txBody, tc.firstChild)
    return txBody
}

/**  the text of a row or column cell value  */
const cellText = (value: RichText | number | boolean): RichText =>
    typeof value === "number" || typeof value === "boolean" ? String(value) : value

/**  the children of `a:tcPr` that follow its fill (schema order)  */
const CELL_FILL_FOLLOWERS = [ "a:headers", "a:extLst" ]

/**  the cell borders of `a:tcPr` (sides and diagonals)  */
const CELL_BORDERS = [ "a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:lnTlToBr", "a:lnBlToTr" ]

/**  the cell fills a table style replaces (a picture fill stays)  */
const STYLED_FILLS = [ "a:noFill", "a:solidFill", "a:gradFill", "a:pattFill" ]

/**  the table style options of `a:tblPr`  */
const BANDING = [ "firstRow", "lastRow", "firstCol", "lastCol", "bandRow", "bandCol" ] as const

/**  whether an OOXML boolean attribute is on  */
const isOn = (el: Element | null, attr: string): boolean => [ "1", "true", "on" ].includes(el?.getAttribute(attr) ?? "")

/**  whether a cell is covered by a merge (its content shows in another)  */
const covered = (tc: Element): boolean => isOn(tc, "hMerge") || isOn(tc, "vMerge")

/**  the properties of a cell, created in schema order when missing  */
const cellProps = (tc: Element): Element => ensureChild(tc, "a:tcPr", [ "a:extLst" ])

/**  the cell showing the content of a grid position: the top-left cell
     of the merge covering it, else the cell itself  */
const originCell = (rows: Element[], row: number, col: number): Element | undefined => {
    let [ r, c ] = [ row, col ]
    for (;;) {
        const tc = cellsOf(rows[r] as Element)[c]
        if (tc !== undefined && isOn(tc, "hMerge") && c > 0)
            c--
        else if (tc !== undefined && isOn(tc, "vMerge") && r > 0)
            r--
        else
            return tc
    }
}

/**  the look of a cell for the row banding: its own fill and the color
     of its first run, as XML (empty: none)  */
interface CellLook { fill: Element | null, color: Element | null, key: string }

/**  the look of a cell  */
const lookOf = (tc: Element): CellLook => {
    const fill = childrenOf(childrenOf(tc, [ "a:tcPr" ])[0] ?? null, FILLS)[0] ?? null
    const rPr = firstElement(childrenOf(tc, [ "a:txBody" ])[0] ?? tc, "a:rPr")
    const color = childrenOf(rPr, [ "a:solidFill" ])[0] ?? null
    return { fill, color, key: `${fill === null ? "" : fill.toString()}|${color === null ? "" : color.toString()}` }
}

/**  the look most cells of a row have (ties: the first), null without
     uncovered cells  */
const rowLook = (tr: Element): CellLook | null => {
    const looks = cellsOf(tr).filter((tc) => !covered(tc)).map(lookOf)
    const count = (key: string): number => looks.filter((l) => l.key === key).length
    return looks.reduce<CellLook | null>((best, l) => best === null || count(l.key) > count(best.key) ? l : best, null)
}

/**  the body rows of a table: without a header row (`firstRow`) and a
     total row (`lastRow`)  */
const bodyRows = (tbl: Element): Element[] => {
    const tblPr = childrenOf(tbl, [ "a:tblPr" ])[0] ?? null
    const rows = rowsOf(tbl)
    return rows.slice(isOn(tblPr, "firstRow") ? 1 : 0, rows.length - (isOn(tblPr, "lastRow") ? 1 : 0))
}

/**  the explicit row banding of a table: the looks of its even and odd
     body rows when they alternate (at least three body rows, or two
     with a fill on the second only -- el.add's `altRowBg`), null when
     the rows are not banded by their own fills  */
const rowBanding = (tbl: Element): [ CellLook, CellLook ] | null => {
    const looks = bodyRows(tbl).map(rowLook)
    const [ even, odd ] = looks
    if (even === null || odd === null || even === undefined || odd === undefined || even.key === odd.key)
        return null
    if (looks.length === 2 && !(even.fill === null && odd.fill !== null))
        return null
    return looks.every((l, i) => l?.key === (i % 2 === 0 ? even : odd).key) ? [ even, odd ] : null
}

/**  give a cell a look: its fill and the color of every run  */
const setLook = (tc: Element, look: CellLook): void => {
    const tcPr = cellProps(tc)
    for (const old of childrenOf(tcPr, FILLS))
        tcPr.removeChild(old)
    if (look.fill !== null)
        insertOrdered(tcPr, look.fill.cloneNode(true) as Element, CELL_FILL_FOLLOWERS)
    for (const rPr of bodyRunProps(childrenOf(tc, [ "a:txBody" ])[0] ?? null)) {
        for (const old of childrenOf(rPr, [ "a:solidFill" ]))
            rPr.removeChild(old)
        if (look.color !== null)
            insertOrdered(rPr, look.color.cloneNode(true) as Element, RUN_FILL_FOLLOWERS)
    }
}

/**  band the body rows of a table again after rows went or came: each
     row's cells that have the row's look take the look of its parity  */
const reband = (tbl: Element, banding: [ CellLook, CellLook ]): void => {
    bodyRows(tbl).forEach((tr, i) => {
        const want = banding[i % 2] as CellLook
        const now = rowLook(tr)
        if (now === null || now.key === want.key)
            return
        for (const tc of cellsOf(tr))
            if (!covered(tc) && lookOf(tc).key === now.key)
                setLook(tc, want)
    })
}

/**  a cell taken out of its merges, links and row id: a copy for a new
     row or column  */
const freshCell = (tc: Element): Element => {
    const copy = tc.cloneNode(true) as Element
    for (const attr of [ "gridSpan", "rowSpan", "hMerge", "vMerge" ])
        copy.removeAttribute(attr)
    for (const link of [ ...elements(copy, "a:hlinkClick"), ...elements(copy, "a:hlinkMouseOver") ])
        link.parentNode?.removeChild(link)
    return copy
}

/**  give a table a style: `a:tableStyleId` (an inline style goes), the
     cells lose the fills, borders, text colors and bold the style draws  */
const setTableStyle = (tbl: Element, style: string): void => {
    const doc = tbl.ownerDocument as Document
    const tblPr = ensureChild(tbl, "a:tblPr", [ "a:tblGrid", "a:tr", "a:extLst" ])
    for (const old of childrenOf(tblPr, [ "a:tableStyle", "a:tableStyleId" ]))
        tblPr.removeChild(old)
    const id = doc.createElementNS(NS_A, "a:tableStyleId")
    id.appendChild(doc.createTextNode(style))
    insertOrdered(tblPr, id, [ "a:extLst" ])
    for (const tc of rowsOf(tbl).flatMap(cellsOf)) {
        const tcPr = childrenOf(tc, [ "a:tcPr" ])[0] ?? null
        for (const old of childrenOf(tcPr, [ ...CELL_BORDERS, ...STYLED_FILLS ]))
            tcPr?.removeChild(old)
        for (const rPr of bodyRunProps(childrenOf(tc, [ "a:txBody" ])[0] ?? null)) {
            rPr.removeAttribute("b")
            for (const old of childrenOf(rPr, [ "a:solidFill" ]))
                rPr.removeChild(old)
        }
    }
}

/**  the paragraph alignment of a cell alignment  */
const ALIGN: Record<string, string> = { left: "l", center: "ctr", right: "r" }

/**  format a cell: its text in its own format, a fill (its text then
     contrasting with it unless a color is given), text color, bold and
     alignment of every run and paragraph  */
const setCell = (tc: Element, cell: NonNullable<PlannedEdit["set"]["cells"]>[number], lang: string,
    palette: Partial<Record<SchemeColor, string>>): void => {
    if (cell.text !== undefined)
        setBodyText(cellBody(tc), cell.text, false, lang, true)
    if (cell.fill !== undefined) {
        const tcPr = cellProps(tc)
        setSolidFill(tcPr, cell.fill, CELL_FILL_FOLLOWERS)
        setAlpha(childrenOf(childrenOf(tcPr, [ "a:solidFill" ])[0] ?? null, COLORS)[0] ?? null, cell.transparency ?? 0)
    }
    const color = cell.color ?? (cell.fill === undefined ? undefined : contrastSlot(cell.fill, cell.transparency, palette))
    const body = color === undefined && cell.bold === undefined && cell.align === undefined ? null : cellBody(tc)
    if (color !== undefined)
        setRunColor(body, color)
    if (cell.bold !== undefined)
        for (const rPr of bodyRunProps(body))
            rPr.setAttribute("b", cell.bold ? "1" : "0")
    if (cell.align !== undefined)
        for (const p of childrenOf(body, [ "a:p" ])) {
            let pPr = childrenOf(p, [ "a:pPr" ])[0]
            if (pPr === undefined) {
                pPr = (tc.ownerDocument as Document).createElementNS(NS_A, "a:pPr")
                p.insertBefore(pPr, p.firstChild)
            }
            pPr.setAttribute("algn", ALIGN[cell.align] as string)
        }
}

/**  the sum of a table's column widths  */
const tableWidth = (tbl: Element): number =>
    childrenOf(childrenOf(tbl, [ "a:tblGrid" ])[0] ?? null, [ "a:gridCol" ])
        .reduce((sum, gc) => sum + (Number(gc.getAttribute("w") ?? "0") || 0), 0)

/**  edit a table in the planner's order: remove rows, then columns, add
     rows (in the format of the neighbouring body row), then columns (in
     the format and width of the neighbouring column), band the body rows
     again when their own fills banded them, set the style and its
     options, set cells; the frame's height and width follow  */
const editTable = (shape: Element, set: PlannedEdit["set"], lang: string, palette: Partial<Record<SchemeColor, string>>): void => {
    const tbl = firstElement(shape, "a:tbl")
    if (tbl === null)
        throw new PptcError("E_ENGINE", "table element without a:tbl")
    const doc = shape.ownerDocument as Document
    const before = { h: tableHeight(tbl), w: tableWidth(tbl) }
    const banding = set.removeRows !== undefined || set.addRows !== undefined ? rowBanding(tbl) : null
    for (const row of [ ...new Set(set.removeRows ?? []) ].sort((a, b) => b - a)) {
        const tr = rowsOf(tbl)[row]
        if (tr !== undefined)
            tbl.removeChild(tr)

        /*  without its header row the table has none  */
        if (row === 0)
            childrenOf(tbl, [ "a:tblPr" ])[0]?.removeAttribute("firstRow")
    }
    const grid = childrenOf(tbl, [ "a:tblGrid" ])[0] ?? null
    for (const col of [ ...new Set(set.removeCols ?? []) ].sort((a, b) => b - a)) {
        const gridCol = childrenOf(grid, [ "a:gridCol" ])[col]
        if (gridCol !== undefined)
            grid?.removeChild(gridCol)
        for (const tr of rowsOf(tbl)) {
            const tc = cellsOf(tr)[col]
            if (tc !== undefined)
                tr.removeChild(tc)
        }
    }
    if (set.addRows !== undefined) {
        const rows = rowsOf(tbl)
        const at = set.addRows.at ?? rows.length

        /*  the row above is the format model -- but the header row 0 only
            when no body row follows: at 1 the first body row is the model  */
        const model = at === 1 && rows.length > 1 ? rows[1] : rows[at > 0 ? at - 1 : 0]
        if (model === undefined)
            throw new PptcError("E_ENGINE", "table without rows")
        const anchor = rows[at] ?? childrenOf(tbl, [ "a:extLst" ])[0] ?? null
        for (const values of set.addRows.rows) {
            const tr = model.cloneNode(true) as Element

            /*  the copy is a row of its own: no merges, no row id  */
            for (const ext of childrenOf(tr, [ "a:extLst" ]))
                tr.removeChild(ext)
            cellsOf(tr).forEach((tc, i) => {
                const fresh = freshCell(tc)
                tr.replaceChild(fresh, tc)
                setBodyText(cellBody(fresh), cellText(values[i] ?? ""), false, lang, true)
            })
            tbl.insertBefore(tr, anchor)
        }
    }
    if (set.addCols !== undefined && grid !== null) {
        const gridCols = childrenOf(grid, [ "a:gridCol" ])
        const at = set.addCols.at ?? gridCols.length
        const n = set.addCols.cols?.length ?? set.addCols.count ?? 0
        const model = at > 0 ? at - 1 : 0

        /*  the new columns take the width of their neighbour  */
        const anchor = gridCols[at] ?? childrenOf(grid, [ "a:extLst" ])[0] ?? null
        for (let i = 0; i < n; i++) {
            const gridCol = doc.createElementNS(NS_A, "a:gridCol")
            gridCol.setAttribute("w", gridCols[model]?.getAttribute("w") ?? "0")
            grid.insertBefore(gridCol, anchor)
        }

        /*  and in each row the format of the cell showing the neighbour  */
        const rows = rowsOf(tbl)
        rows.forEach((tr, r) => {
            const source = originCell(rows, r, model)
            if (source === undefined)
                throw new PptcError("E_ENGINE", `table row ${r} without column ${model}`)
            const next = cellsOf(tr)[at] ?? childrenOf(tr, [ "a:extLst" ])[0] ?? null
            for (let i = 0; i < n; i++) {
                const tc = freshCell(source)
                setBodyText(cellBody(tc), cellText(set.addCols?.cols?.[i]?.[r] ?? ""), false, lang, true)
                tr.insertBefore(tc, next)
            }
        })
    }
    if (banding !== null)
        reband(tbl, banding)
    if (set.style !== undefined)
        setTableStyle(tbl, set.style)
    if (set.banding !== undefined) {
        const tblPr = ensureChild(tbl, "a:tblPr", [ "a:tblGrid", "a:tr", "a:extLst" ])
        for (const flag of BANDING) {
            const value = set.banding[flag]
            if (value === true)
                tblPr.setAttribute(flag, "1")
            else if (value === false)
                tblPr.removeAttribute(flag)
        }
    }
    for (const cell of set.cells ?? []) {
        const tc = cellsOf(rowsOf(tbl)[cell.row] as Element)[cell.col]
        if (tc === undefined)
            throw new PptcError("E_ENGINE", `table cell ${cell.row},${cell.col} not found`)
        setCell(tc, cell, lang, palette)
    }
    const after = { h: tableHeight(tbl), w: tableWidth(tbl) }
    const ext = childrenOf(transformOf(shape), [ "a:ext" ])[0]
    if (after.h !== before.h && ext !== undefined && after.h > 0)
        ext.setAttribute("cy", String(after.h))
    if (after.w !== before.w && ext !== undefined && after.w > 0)
        ext.setAttribute("cx", String(after.w))
}

/**  the content hash of a part, null when it is missing  */
const partDigest = async (pkg: Package, part: string | null): Promise<string | null> => {
    const file = part === null ? null : pkg.zip.file(part)
    return file === null || file === undefined ? null : digestBytes(await file.async("nodebuffer"))
}

/**  an image an op replaced: the content hashes of the image parts the
     element showed and of the new one (null: the element went without a
     successor, a removed footer-band placeholder)  */
export interface ImageSwap {
    from: string[]
    to: string | null
}

/**  replace the image of a picture: a new media part, the blip (and an SVG
     extension) pointing at it, a crop cut to fit the frame centered -- or,
     for a contained picture (a negative inset), the new image contained  */
const replaceImage = async (pkg: Package, slidePart: string, rels: Document, shape: Element, file: string,
    focus: { x: number, y: number } | null): Promise<ImageSwap> => {
    const doc = shape.ownerDocument as Document
    const blipFill = childrenOf(shape, [ "p:blipFill" ])[0] ?? null
    const blip = childrenOf(blipFill, [ "a:blip" ])[0] ?? null
    if (blipFill === null || blip === null)
        throw new PptcError("E_ADDR_NOTFOUND", `slide ${slidePart}: the picture has no image`)
    const targets = new Map(pkg.targets(slidePart, rels).map((t) => [ t.id, t.target ]))
    const svgBlips = elements(blip, "asvg:svgBlip")
    const from: string[] = []
    for (const id of [ blip.getAttributeNS(NS_R, "embed"), ...svgBlips.map((s) => s.getAttributeNS(NS_R, "embed")) ]) {
        const hash = await partDigest(pkg, targets.get(id ?? "") ?? null)
        if (hash !== null)
            from.push(hash)
    }

    const bytes = readFileSync(file)
    const ext = path.extname(file).slice(1).toLowerCase() || "png"
    const media = pkg.alloc.part("ppt/media", "image", `.${ext}`)
    pkg.write(media, bytes)
    await pkg.typePart(media, "", media)
    const rid = pkg.addRel(rels, `${REL}/image`, `../media/${path.posix.basename(media)}`)
    blip.setAttributeNS(NS_R, "r:embed", rid)
    blip.removeAttributeNS(NS_R, "link")

    /*  an SVG shows through the SVG extension (the blip carries the same
        bytes, as el.add's generator writes them); other images drop it  */
    for (const svg of svgBlips) {
        const extEl = svg.parentNode as Element
        const extLst = extEl.parentNode as Element
        extLst.removeChild(extEl)
        if (childrenOf(extLst, [ "a:ext" ]).length === 0)
            extLst.parentNode?.removeChild(extLst)
    }
    if (ext === "svg") {
        const extLst = ensureChild(blip, "a:extLst", [])
        const extEl = doc.createElementNS(NS_A, "a:ext")
        extEl.setAttribute("uri", SVG_EXT)
        const svg = doc.createElementNS(NS_ASVG, "asvg:svgBlip")
        svg.setAttributeNS(NS_R, "r:embed", rid)
        extEl.appendChild(svg)
        extLst.appendChild(extEl)
    }

    /*  the frame stays; the image covers it, cut off centered to the
        frame's aspect (an old crop is cut anew), or -- in a contained
        picture, whose insets letterbox the old image (a negative one) --
        it is contained whole; an unknown image size or frame stretches,
        a tiled fill stays as it is  */
    const srcRect = childrenOf(blipFill, [ "a:srcRect" ])[0]
    const contained = srcRect !== undefined && [ "l", "t", "r", "b" ].some((a) => Number(srcRect.getAttribute(a) ?? "0") < 0)
    fitToFrame(shape, imageSize(bytes), contained && focus === null ? "contain" : "crop", focus)
    return { from, to: digestBytes(bytes) }
}

/**  the pixel size of a picture's image, null when unknown  */
export const pictureSize = async (pkg: Package, part: string, rels: Document, pic: Element): Promise<ImageSize | null> => {
    const embed = firstElement(pic, "a:blip")?.getAttributeNS(NS_R, "embed") ?? ""
    const target = pkg.targets(part, rels).find((t) => t.id === embed)?.target ?? null
    const file = target === null ? null : pkg.zip.file(target)
    return file === null || file === undefined ? null : imageSize(await file.async("nodebuffer"))
}

/**
 *  The crop of a picture (`a:srcRect` insets, 1/1000 %), null without one.
 *
 *  @param pic - the picture
 *  @returns the insets
 */
export const cropOf = (pic: Element): SrcRect | null => {
    const src = childrenOf(childrenOf(pic, [ "p:blipFill" ])[0] ?? null, [ "a:srcRect" ])[0]
    if (src === undefined)
        return null
    const [ l, t, r, b ] = [ "l", "t", "r", "b" ].map((a) => Number(src.getAttribute(a) ?? "0") || 0) as [ number, number, number, number ]
    return { l, t, r, b }
}

/**
 *  Cut the image of a picture anew to fit its frame (`a:srcRect`); an
 *  unknown image size or frame stretches, a tiled fill stays as it is.
 *
 *  @param shape - the picture
 *  @param size - the image's pixel size, null when unknown
 *  @param fit - how the image takes the frame
 *  @param focus - a crop's focus (the point of the image kept visible),
 *                 null for the centre
 */
export const fitToFrame = (shape: Element, size: ImageSize | null, fit: ImageFit, focus: { x: number, y: number } | null = null): void => {
    const blipFill = childrenOf(shape, [ "p:blipFill" ])[0] ?? null
    const box = boxOf(transformOf(shape))
    if (blipFill === null || box === null || childrenOf(blipFill, [ "a:tile" ]).length > 0)
        return
    let srcRect = childrenOf(blipFill, [ "a:srcRect" ])[0]
    const crop = fitImage(box, size, fit, focus)
    if (srcRect === undefined && crop !== null)
        srcRect = ensureChild(blipFill, "a:srcRect", [ "a:tile", "a:stretch" ])
    if (srcRect !== undefined) {
        for (const a of [ "l", "t", "r", "b" ])
            srcRect.removeAttribute(a)
        for (const [ side, value ] of Object.entries(crop ?? {}))
            if (value !== 0)
                srcRect.setAttribute(side, String(value))
    }
}

/**
 *  Apply one el.set to an existing top-level element.
 *
 *  @param pkg - the deck package
 *  @param slidePart - the slide part
 *  @param rels - the slide's relationships
 *  @param shape - the element
 *  @param edit - the planned edit
 *  @param lang - the language of runs that state none
 *  @param listStyle - the list style the element inherits when it is a
 *                     placeholder (bullets by level), null when unknown
 *  @param palette - the slide's theme slots as RRGGBB, for the text
 *                   color on a table cell's new fill
 *  @returns the image the edit replaced, null when it replaced none
 */
export const applyEdit = async (pkg: Package, slidePart: string, rels: Document, shape: Element,
    edit: PlannedEdit, lang: string, listStyle: ListStyle | null = null,
    palette: Partial<Record<SchemeColor, string>> = {}): Promise<ImageSwap | null> => {
    const { set } = edit
    if (set.text !== undefined)
        setShapeText(shape, set.text, false, lang, true, listStyle)
    if (set.fontColor !== undefined)
        for (const rPr of runProps(shape))
            setSolidFill(rPr, set.fontColor, RUN_FILL_FOLLOWERS)
    if (set.columns !== undefined || set.columnGap !== undefined) {
        const txBody = textBodyOf(shape, true)
        if (txBody !== null)
            setColumns(txBody, set.columns, set.columnGap)
    }

    /*  the frame first: a new image is cut to fit the final frame -- a
        table's last: it scales the rows and columns the op added too  */
    const table = [ set.addRows, set.removeRows, set.addCols, set.removeCols ].some((f) => f !== undefined)
    if (set.frame !== undefined && !table)
        setFrame(shape, set.frame)
    const focus = set.focus === undefined ? null : focusPoint(set.focus)
    const swap = set.image === undefined ? null : await replaceImage(pkg, slidePart, rels, shape, set.image, focus)
    /*  a focus alone: the picture's image cut anew to cover its frame  */
    if (set.image === undefined && focus !== null)
        fitToFrame(shape, await pictureSize(pkg, slidePart, rels, shape), "crop", focus)
    if (set.fill !== undefined || set.transparency !== undefined) {
        const props = shapeProps(shape)
        const color = (): Element | null =>
            props === null ? null : childrenOf(childrenOf(props, [ "a:solidFill" ])[0] ?? null, COLORS)[0] ?? null

        /*  a new fill keeps the element's transparency  */
        const alpha = childrenOf(color(), [ "a:alpha" ])[0]?.getAttribute("val") ?? null
        if (props !== null && set.fill !== undefined)
            setShapeFill(props, set.fill)
        const transparency = set.transparency ?? (alpha === null ? 0 : (100000 - Number(alpha)) / 1000)
        if (typeof set.fill !== "object")
            setAlpha(color(), transparency)
    }
    if (set.border !== undefined)
        setLineFill(outlineOf(shape), set.border)
    const props = shapeProps(shape)
    if (props !== null && (set.shadow !== undefined || set.glow !== undefined))
        setEffects(props, set.shadow, set.glow)
    if (props !== null && set.radius !== undefined) {
        const box = boxOf(transformOf(shape))
        setRadius(props, set.radius, box === null ? 0 : Math.min(box.w, box.h))
    }
    if (set.borderPt !== undefined)
        outlineOf(shape).setAttribute("w", String(Math.round(set.borderPt * 12700)))
    if (set.dash !== undefined) {
        const ln = outlineOf(shape)
        for (const old of childrenOf(ln, [ "a:prstDash", "a:custDash" ]))
            ln.removeChild(old)
        const dash = (shape.ownerDocument as Document).createElementNS(NS_A, "a:prstDash")
        dash.setAttribute("val", ooxmlDash(set.dash))
        insertOrdered(ln, dash, [ "a:round", "a:bevel", "a:miter", "a:headEnd", "a:tailEnd", "a:extLst" ])
    }
    if (set.rename !== undefined)
        firstElement(shape, "p:cNvPr")?.setAttribute("name", set.rename)
    if (set.altText !== undefined)
        setDescription(shape, "descr", set.altText)
    if (set.title !== undefined)
        setDescription(shape, "title", set.title)
    if (set.hyperlink !== undefined)
        setClickLink(shape, set.hyperlink)
    if ([ set.cells, set.addRows, set.removeRows, set.addCols, set.removeCols, set.style, set.banding ].some((f) => f !== undefined))
        editTable(shape, set, lang, palette)
    if (set.frame !== undefined && table)
        setFrame(shape, set.frame)
    return swap
}

/**
 *  Apply a text.replace to the text of a SmartArt graphic: the node texts
 *  of its data part (`dgm:t`) and, when they changed, the shapes of its
 *  drawing part alike -- so PowerPoint shows the new text without laying
 *  the graphic out anew.
 *
 *  @param pkg - the deck package
 *  @param slidePart - the slide part
 *  @param rels - the slide's relationships
 *  @param frame - the SmartArt's graphic frame
 *  @param replace - the planned replace
 *  @returns the replacements in the node texts and the slide's
 *           relationship ids of the parts that changed
 */
export const replaceInSmartArt = async (pkg: Package, slidePart: string, rels: Document, frame: Element,
    replace: PlannedReplace): Promise<{ count: number, parts: string[] }> => {
    const targetOf = new Map(pkg.targets(slidePart, rels).map((t) => [ t.id, t.target ]))
    const dm = firstElement(frame, "dgm:relIds")?.getAttribute("r:dm") ?? ""
    const dataPart = targetOf.get(dm) ?? null
    if (dataPart === null || !pkg.has(dataPart))
        return { count: 0, parts: [] }
    const data = await pkg.xml(dataPart)
    let count = 0
    for (const t of elements(data, "dgm:t"))
        count += replaceInBody(t, replace).count
    if (count === 0)
        return { count, parts: [] }
    pkg.write(dataPart, data)
    const parts = [ dm ]
    const relId = firstElement(data, "dsp:dataModelExt")?.getAttribute("relId") ?? ""
    const drawingPart = targetOf.get(relId) ?? null
    if (drawingPart !== null && pkg.has(drawingPart)) {
        const drawing = await pkg.xml(drawingPart)
        for (const txBody of elements(drawing, "dsp:txBody"))
            replaceInBody(txBody, replace)
        pkg.write(drawingPart, drawing)
        parts.push(relId)
    }
    return { count, parts }
}

/**
 *  Apply a text.replace to the content a slide carried before the apply:
 *  every text body of its shapes (group members included) and every table
 *  cell, but what an earlier op of the document replaced or removed.
 *
 *  @param slide - the slide DOM (changed in place)
 *  @param replace - the planned replace
 *  @returns the number of replacements, the relationship ids the
 *           removed runs referenced and the SmartArt graphics the
 *           replace reaches (their parts: `replaceInSmartArt`)
 */
export const replaceExisting = (slide: Document, replace: PlannedReplace): { count: number, refs: string[], diagrams: Element[] } => {
    const spTree = firstElement(slide, "p:spTree")
    let count = 0
    const refs: string[] = []
    const diagrams: Element[] = []
    const take = (done: { count: number, dropped: Element[] }): void => {
        count += done.count
        for (const run of done.dropped)
            refs.push(...relRefs(run).map((ref) => ref.attr.value))
    }
    /*  the text bodies and table cells of one element by its key (a
        group's child by its path); a group's children each by theirs --
        one an earlier op changed is left out  */
    const replaceIn = (shape: Element, key: string): void => {
        if (shape.nodeName === "p:grpSp") {
            for (const child of childrenOf(shape).filter((c) => c.nodeName !== "p:nvGrpSpPr" && c.nodeName !== "p:grpSpPr")) {
                const childKey = elementKey([ ...keyPath(key), firstElement(child, "p:cNvPr")?.getAttribute("name") ?? "" ])
                if (!replace.skip.includes(childKey))
                    replaceIn(child, childKey)
            }
            return
        }
        if (shape.nodeName === "p:graphicFrame" && firstElement(shape, "dgm:relIds") !== null)
            diagrams.push(shape)
        for (const txBody of elements(shape, "p:txBody"))
            take(replaceInBody(txBody, replace))
        for (const tbl of elements(shape, "a:tbl"))
            rowsOf(tbl).forEach((tr, row) => {
                cellsOf(tr).forEach((tc, col) => {
                    const body = childrenOf(tc, [ "a:txBody" ])[0]
                    if (body !== undefined && !replace.skipCells.some((c) => c.name === key && (c.row === row || c.row === -1)
                        && (c.col === col || c.col === -1)))
                        take(replaceInBody(body, replace))
                })
            })
    }
    for (let n = spTree?.firstChild ?? null; n !== null; n = n.nextSibling) {
        if (n.nodeType !== 1)
            continue
        const shape = n as Element
        const name = firstElement(shape, "p:cNvPr")?.getAttribute("name") ?? ""
        const phType = shape.nodeName === "p:sp" ? firstElement(shape, "p:ph")?.getAttribute("type") ?? null : null
        if (replace.skip.includes(name) || (phType !== null && replace.skip.includes(`@${phType}`)))
            continue
        replaceIn(shape, name)
    }
    return { count, refs, diagrams }
}

/**
 *  Apply a text.replace to speaker notes: the text of the notes body
 *  placeholder.
 *
 *  @param notes - the notes DOM (changed in place)
 *  @param replace - the planned replace
 *  @returns the number of replacements
 */
export const replaceNotes = (notes: Document, replace: PlannedReplace): number => {
    let count = 0
    for (const sp of elements(notes, "p:sp"))
        if (firstElement(sp, "p:ph")?.getAttribute("type") === "body")
            for (const txBody of elements(sp, "p:txBody"))
                count += replaceInBody(txBody, replace).count
    return count
}
