/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/el-set-table: el.set on tables. An existing table is modelled
**  through the document (rows, columns, merges, header row, sizes), so
**  cell, row and column addresses fail at plan time; a table planned in
**  the document gets its payload patched in the engine's order.
*/

import { PptcError } from "../../infra/errors.js"
import type { ElementSpec, RichText, TableCell } from "../../schema/payloads.js"
import type { DeckTableStyle } from "../table-styles.js"
import type { ShapeInfo } from "../model.js"
import { layoutTable } from "../table-grid.js"
import { checkTable, tableStyleId } from "./elements.js"
import type { ElementPatch, PlannedEdit } from "./registry.js"

/**  a merged cell of a table: its top-left grid position and spans  */
interface Merge { row: number, col: number, rowspan: number, colspan: number }

/**  an existing table as the document has changed it so far: for every
     current row and column the one it was before the apply (null: added),
     the merged cells, and the original cells whose text an el.set has
     overwritten  */
export interface TableModel {
    origin: (number | null)[]
    colOrigin: (number | null)[]
    cols: number
    merges: Merge[]
    overwritten: Set<string>
    /**  whether row 0 is the table's header row  */
    header: boolean
    /**  the column widths and (estimated: the frame's height shared
         evenly, an automatic row at least AUTO_ROW) row heights in
         inches, as the engine sizes them -- the frame follows their sums  */
    widths: number[]
    heights: number[]
}

/**  the height an automatic row (`h` 0) is taken to have at least: a
     line of small text with the cell margins. Its frame does not grow
     with it (PowerPoint fits it when it opens the deck), so the rows a
     table gained over several applies count only by this estimate  */
const AUTO_ROW = 0.3

/**  scale sizes to a total, as the engine scales a table to its frame  */
const scaleTo = (sizes: number[], total: number): number[] => {
    const sum = sizes.reduce((a, b) => a + b, 0)
    return sum > 0 ? sizes.map((v) => v * total / sum) : sizes
}

/**  the merge a grid cell lies in, null outside every merge  */
const mergeAt = (merges: Merge[], row: number, col: number): Merge | null =>
    merges.find((m) => m.row <= row && row < m.row + m.rowspan && m.col <= col && col < m.col + m.colspan) ?? null

/**  a merge spanning rows across the boundary above `row`  */
const spansInto = (merges: Merge[], row: number): Merge | null =>
    merges.find((m) => m.rowspan > 1 && m.row < row && row < m.row + m.rowspan) ?? null

/**  a merge spanning columns across the boundary left of `col`  */
const spansAcross = (merges: Merge[], col: number): Merge | null =>
    merges.find((m) => m.colspan > 1 && m.col < col && col < m.col + m.colspan) ?? null

/**  a merge spanning several columns, one of them `col`  */
const mergedColumn = (merges: Merge[], col: number): Merge | null =>
    merges.find((m) => m.colspan > 1 && m.col <= col && col < m.col + m.colspan) ?? null

/**  the columns of an el.set removeCols, highest first, checked against
     the table's columns and horizontal merges  */
const columnsToRemove = (set: ElementPatch, cols: number, merges: Merge[], fail: (message: string) => never): number[] => {
    const remove = [ ...new Set(set.removeCols ?? []) ].sort((a, b) => b - a)
    for (const col of remove) {
        if (col >= cols)
            fail(`column ${col} is out of range (0-${cols - 1})`)
        const merge = mergedColumn(merges, col)
        if (merge !== null)
            fail(`column ${col} is part of the merged cell at row ${merge.row}, column ${merge.col}`)
    }
    if (remove.length >= cols)
        fail("a table keeps at least one column")
    return remove
}

/**  the position and count of an el.set addCols, checked against the
     table's columns, rows and horizontal merges  */
const columnsToAdd = (add: NonNullable<ElementPatch["addCols"]>, cols: number, rows: number, merges: Merge[],
    fail: (message: string) => never): { at: number, n: number } => {
    const at = add.at ?? cols
    if (at > cols)
        fail(`column position ${at} is out of range (0-${cols})`)
    const merge = spansAcross(merges, at)
    if (merge !== null)
        fail(`column position ${at} lies inside the merged cell at row ${merge.row}, column ${merge.col}`)
    for (const [ i, col ] of (add.cols ?? []).entries())
        if (col.length !== rows)
            fail(`added column ${i} has ${col.length} value(s), the table has ${rows} row(s)`)
    return { at, n: add.cols?.length ?? add.count ?? 0 }
}

/**
 *  Apply the table fields of one el.set to the model of a table, in the
 *  engine's order -- rows and columns removed, then added, the style
 *  options, the cells, a new frame size last (it scales the rows and
 *  columns, the new ones included) -- E_SCHEMA when an address is out of
 *  range, a row of a vertical or a column of a horizontal merge is
 *  removed, a row or column is inserted into one, or a cell covered by a
 *  merge is set.
 *
 *  @param model - the table model (changed in place)
 *  @param set - the el.set fields
 *  @param name - the element name for messages
 */
export const applyTableEdit = (model: TableModel, set: ElementPatch, name: string): void => {
    const fail = (message: string): never => {
        throw new PptcError("E_SCHEMA", `table '${name}': ${message}`)
    }
    if (set.removeRows !== undefined) {
        const rows = [ ...new Set(set.removeRows) ].sort((a, b) => b - a)
        for (const row of rows) {
            if (row >= model.origin.length)
                fail(`row ${row} is out of range (0-${model.origin.length - 1})`)
            const merge = model.merges.find((m) => m.rowspan > 1 && m.row <= row && row < m.row + m.rowspan)
            if (merge !== undefined)
                fail(`row ${row} is part of the merged cell at row ${merge.row}, column ${merge.col}`)
        }
        if (rows.length >= model.origin.length)
            fail("a table keeps at least one row")
        if (rows.includes(0))
            model.header = false
        for (const row of rows) {
            model.origin.splice(row, 1)
            model.heights.splice(row, 1)
            model.merges = model.merges.filter((m) => m.row !== row)
                .map((m) => m.row > row ? { ...m, row: m.row - 1 } : m)
        }
    }
    if (set.removeCols !== undefined)
        for (const col of columnsToRemove(set, model.cols, model.merges, fail)) {
            model.colOrigin.splice(col, 1)
            model.widths.splice(col, 1)
            model.cols--
            model.merges = model.merges.filter((m) => m.col !== col)
                .map((m) => m.col > col ? { ...m, col: m.col - 1 } : m)
        }
    if (set.addRows !== undefined) {
        const at = set.addRows.at ?? model.origin.length
        if (at > model.origin.length)
            fail(`row position ${at} is out of range (0-${model.origin.length})`)
        if (at === 0 && model.header)
            fail("row 0 is the header row -- insert at 1 or later")
        const merge = spansInto(model.merges, at)
        if (merge !== null)
            fail(`row position ${at} lies inside the merged cell at row ${merge.row}, column ${merge.col}`)
        for (const [ i, row ] of set.addRows.rows.entries())
            if (row.length !== model.cols)
                fail(`added row ${i} has ${row.length} cell(s), the table has ${model.cols} column(s)`)
        const n = set.addRows.rows.length
        const like = model.heights[at === 1 && model.heights.length > 1 ? 1 : at > 0 ? at - 1 : 0] ?? 0
        model.origin.splice(at, 0, ...new Array<null>(n).fill(null))
        model.heights.splice(at, 0, ...new Array<number>(n).fill(like))
        model.merges = model.merges.map((m) => m.row >= at ? { ...m, row: m.row + n } : m)
    }
    if (set.addCols !== undefined) {
        const { at, n } = columnsToAdd(set.addCols, model.cols, model.origin.length, model.merges, fail)
        model.colOrigin.splice(at, 0, ...new Array<null>(n).fill(null))
        model.widths.splice(at, 0, ...new Array<number>(n).fill(model.widths[at > 0 ? at - 1 : 0] ?? 0))
        model.cols += n
        model.merges = model.merges.map((m) => m.col >= at ? { ...m, col: m.col + n } : m)
    }
    if (set.banding?.firstRow !== undefined)
        model.header = set.banding.firstRow
    for (const cell of set.cells ?? []) {
        if (cell.row >= model.origin.length || cell.col >= model.cols)
            fail(`cell row ${cell.row}, column ${cell.col} is out of range `
                + `(${model.origin.length} row(s), ${model.cols} column(s))`)
        const merge = mergeAt(model.merges, cell.row, cell.col)
        if (merge !== null && (merge.row !== cell.row || merge.col !== cell.col))
            fail(`cell row ${cell.row}, column ${cell.col} is covered by the merged cell at row ${merge.row}, column ${merge.col}`)
        const origin = model.origin[cell.row]
        const colOrigin = model.colOrigin[cell.col]
        if (cell.text !== undefined && origin !== null && origin !== undefined && colOrigin !== null && colOrigin !== undefined)
            model.overwritten.add(`${origin},${colOrigin}`)
    }
    /*  a new frame size scales the rows and columns, those the op added
        or kept: the table takes the size the op gives  */
    if (set.frame?.w !== undefined)
        model.widths = scaleTo(model.widths, set.frame.w)
    if (set.frame?.h !== undefined)
        model.heights = scaleTo(model.heights, set.frame.h)
}

/**
 *  The model of an existing table after the el.set edits planned for it
 *  so far.
 *
 *  @param shape - the table as read from the deck
 *  @param edits - the planned edits of the slide
 *  @returns the table model
 */
export const tableModel = (shape: ShapeInfo, edits: PlannedEdit[]): TableModel => {
    const rows = shape.table ?? []
    const cols = shape.colWidths?.length ?? rows[0]?.length ?? 0
    const model: TableModel = {
        origin: rows.map((_, i) => i),
        colOrigin: [ ...Array(cols).keys() ],
        cols,
        merges: (shape.merges ?? []).map((m) => ({ ...m })),
        overwritten: new Set(),
        header: shape.headerRow === true,
        widths: [ ...shape.colWidths ?? new Array<number>(cols).fill((shape.frame?.w ?? 0) / Math.max(1, cols)) ],
        heights: rows.map((_, i) => {
            const even = (shape.frame?.h ?? 0) / Math.max(1, rows.length)
            const own = shape.rowHeights?.[i]
            return own === 0 ? Math.max(even, AUTO_ROW) : even
        })
    }
    for (const edit of edits)
        if (edit.name === shape.name)
            applyTableEdit(model, edit.set, shape.name)
    return model
}

/**  a row cell of el.set as a table payload cell  */
const payloadCell = (value: RichText | number | boolean): unknown =>
    typeof value === "object" ? { text: value } : value

/**  the format fields of a table payload cell a new column copies  */
const CELL_FORMAT = [ "bold", "fill", "transparency", "color", "align", "valign", "textDirection" ] as const

/**  a planned table cell as an object (a plain value is its text)  */
const cellObject = (cell: unknown): TableCell =>
    typeof cell === "object" && cell !== null ? { ...cell as TableCell } : { text: String(cell) }

/**  a cell object as plain as it can be: its text alone when it has no
     other field  */
const simplest = (cell: TableCell): unknown =>
    Object.keys(cell).every((k) => k === "text") && typeof cell.text === "string" ? cell.text : cell

/**  apply an el.set cell's fields to a planned cell: the text, a fill
     (with its transparency; the text then contrasts with it unless a
     color is given), the text color, bold and alignment  */
const formatCell = (old: unknown, cell: NonNullable<ElementPatch["cells"]>[number]): unknown => {
    const out = cellObject(old)
    if (cell.text !== undefined)
        out.text = cell.text
    if (cell.fill !== undefined) {
        out.fill = cell.fill
        if (cell.transparency !== undefined)
            out.transparency = cell.transparency
        else
            delete out.transparency
        delete out.color
    }
    if (cell.color !== undefined)
        out.color = cell.color
    if (cell.bold !== undefined)
        out.bold = cell.bold
    if (cell.align !== undefined)
        out.align = cell.align
    return simplest(out)
}

/**  a cell of a new column: the value in the format of its neighbour  */
const neighbourCell = (neighbour: unknown, value: RichText | number | boolean | undefined, header: boolean): unknown => {
    const text: RichText = value === undefined ? "" : typeof value === "object" ? value : String(value)
    const format = typeof neighbour === "object" && neighbour !== null
        ? Object.fromEntries(CELL_FORMAT.flatMap((k) => (neighbour as TableCell)[k] === undefined ? [] : [ [ k, (neighbour as TableCell)[k] ] ]))
        : {}
    if (Object.keys(format).length === 0)
        return header || typeof text === "object" || value === undefined ? simplest({ text }) : value
    return { ...format, text }
}

/**  the column widths of a planned table in inches as it is generated,
     null when PptxGenJS chooses them (neither `colWidths` nor a width)  */
const plannedWidths = (spec: Extract<ElementSpec, { type: "table" }>, cols: number): number[] | null => {
    if (spec.colWidths !== undefined) {
        const sum = spec.colWidths.reduce((a, b) => a + b, 0)
        const w = spec.frame.w ?? sum
        return spec.colWidths.map((c) => c * w / sum)
    }
    return spec.frame.w === undefined ? null : new Array<number>(cols).fill(spec.frame.w / cols)
}

/**  set the column widths of a planned table; its width follows them  */
const setPlannedWidths = (spec: Extract<ElementSpec, { type: "table" }>, widths: number[] | null): void => {
    if (widths === null)
        return
    spec.colWidths = widths
    if (spec.frame.w !== undefined)
        spec.frame.w = widths.reduce((a, b) => a + b, 0)
}

/**  patch the table payload of a planned table in the engine's order:
     rows go, columns go, rows come, columns come (in the format and
     width of their neighbour), the style and its options change, cells
     are set by grid position (header row 0)  */
export const patchTable = (spec: Extract<ElementSpec, { type: "table" }>, set: ElementPatch, name: string,
    styles: DeckTableStyle[]): void => {
    const fail = (message: string): never => {
        throw new PptcError("E_SCHEMA", `table '${name}': ${message}`)
    }
    const headers = spec.data.headers !== undefined
    let rows: unknown[][] = [ ...(headers ? [ spec.data.headers as unknown[] ] : []), ...spec.data.rows ]
    let headerKept = headers
    const grid = (): { cols: number, merges: Merge[], cells: { row: number, col: number, colspan: number, rowspan: number }[][] } => {
        const g = layoutTable(rows)
        if (typeof g === "string")
            return fail(g)
        return { cols: g.cols, cells: g.cells, merges: g.cells.flat().filter((c) => c.colspan > 1 || c.rowspan > 1) }
    }
    if (set.removeRows !== undefined) {
        const { merges } = grid()
        const remove = [ ...new Set(set.removeRows) ].sort((a, b) => b - a)
        for (const row of remove) {
            if (row >= rows.length)
                fail(`row ${row} is out of range (0-${rows.length - 1})`)
            const merge = merges.find((m) => m.rowspan > 1 && m.row <= row && row < m.row + m.rowspan)
            if (merge !== undefined)
                fail(`row ${row} is part of the merged cell at row ${merge.row}, column ${merge.col}`)
        }
        for (const row of remove) {
            rows.splice(row, 1)

            /*  without its first row the table has no header row  */
            if (row === 0) {
                headerKept = false
                delete spec.banding?.firstRow
            }
        }
    }
    if (set.removeCols !== undefined) {
        const { cols, cells, merges } = grid()
        const remove = columnsToRemove(set, cols, merges, fail)
        const widths = plannedWidths(spec, cols)
        rows = rows.map((row, r) => row.filter((_, k) => !remove.includes(cells[r]?.[k]?.col ?? -1)))
        setPlannedWidths(spec, widths === null ? null : widths.filter((_, c) => !remove.includes(c)))
        if (spec.colAlign !== undefined)
            spec.colAlign = spec.colAlign.filter((_, c) => !remove.includes(c))
    }
    if (set.addRows !== undefined) {
        const { cols, merges } = grid()
        const at = set.addRows.at ?? rows.length
        if (at > rows.length)
            fail(`row position ${at} is out of range (0-${rows.length})`)
        if (at === 0 && (spec.banding?.firstRow ?? headerKept))
            fail("row 0 is the header row -- insert at 1 or later")
        const merge = spansInto(merges, at)
        if (merge !== null)
            fail(`row position ${at} lies inside the merged cell at row ${merge.row}, column ${merge.col}`)
        for (const [ i, row ] of set.addRows.rows.entries())
            if (row.length !== cols)
                fail(`added row ${i} has ${row.length} cell(s), the table has ${cols} column(s)`)
        rows.splice(at, 0, ...set.addRows.rows.map((row) => row.map(payloadCell)))
    }
    if (set.addCols !== undefined) {
        const { cols, cells, merges } = grid()
        const { at, n } = columnsToAdd(set.addCols, cols, rows.length, merges, fail)
        const add = set.addCols
        const widths = plannedWidths(spec, cols)
        const model = at > 0 ? at - 1 : 0

        /*  the neighbour of a row: the cell covering the model column,
            in that row or merged down from a row above  */
        const neighbour = (r: number): unknown => {
            for (const [ r2, placed ] of cells.entries())
                for (const [ k, c ] of placed.entries())
                    if (c.row <= r && r < c.row + c.rowspan && c.col <= model && model < c.col + c.colspan)
                        return rows[r2]?.[k]
            return undefined
        }
        rows = rows.map((row, r) => {
            const k = (cells[r] ?? []).findIndex((c) => c.col >= at)
            const pos = k < 0 ? row.length : k
            const fresh = [ ...Array(n).keys() ].map((i) => neighbourCell(neighbour(r), add.cols?.[i]?.[r], r === 0 && headerKept))
            return [ ...row.slice(0, pos), ...fresh, ...row.slice(pos) ]
        })
        if (widths !== null)
            setPlannedWidths(spec, [ ...widths.slice(0, at), ...new Array<number>(n).fill(widths[model] as number), ...widths.slice(at) ])
        if (spec.colAlign !== undefined)
            spec.colAlign = [ ...spec.colAlign.slice(0, at), ...new Array(n).fill(spec.colAlign[model]), ...spec.colAlign.slice(at) ]
    }
    if (set.style !== undefined)
        spec.style = tableStyleId(set.style, name, styles)
    if (set.banding !== undefined)
        spec.banding = { ...spec.banding, ...set.banding }
    if (set.cells !== undefined) {
        const { cols, cells, merges } = grid()
        rows = rows.map((row) => [ ...row ])
        for (const cell of set.cells) {
            if (cell.row >= rows.length || cell.col >= cols)
                fail(`cell row ${cell.row}, column ${cell.col} is out of range (${rows.length} row(s), ${cols} column(s))`)
            const k = (cells[cell.row] ?? []).findIndex((c) => c.col === cell.col)
            if (k < 0) {
                const merge = mergeAt(merges, cell.row, cell.col) as Merge
                fail(`cell row ${cell.row}, column ${cell.col} is covered by the merged cell at row ${merge.row}, column ${merge.col}`)
            }
            const row = rows[cell.row] as unknown[]
            row[k] = formatCell(row[k], cell)
        }
    }
    const body = headerKept ? rows.slice(1) : rows
    if (body.length === 0)
        fail("a table keeps at least one body row")
    spec.data = { ...spec.data, ...(headerKept ? { headers: rows[0] as never } : {}), rows: body as never }
    if (!headerKept)
        delete spec.data.headers
    checkTable(spec, name)
}
