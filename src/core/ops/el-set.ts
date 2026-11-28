/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/el-set: plan transformer of `el.set` -- the in-place change of
**  one named element: text, frame, fill (with transparency)/border/font
**  color, alt text and title, the click target (URL or slide link), the
**  image of a picture, the cells and rows of a table, the data of a chart,
**  the stacking order (in op order, after the document's new elements are
**  placed). Every
**  field is checked against the element's type. An element planned earlier
**  in the same document has its spec patched; an existing one gets a
**  planned edit the engine applies after the slide's fills. A table's rows
**  and columns are tracked through the document, so cell addresses, merges
**  and row and column counts are checked at plan time; a table style is
**  resolved to its GUID (built in or the deck's).
*/

import { PptcError } from "../../infra/errors.js"
import type { ElSetOp } from "../../schema/ops.js"
import { ChartSchema, type ChartDataPatch, type ElementSpec, type Paragraph, type RichText,
    type TableCell } from "../../schema/payloads.js"
import type { DeckTableStyle } from "../table-styles.js"
import { seedPlaceholderName, type ChartInfo, type Frame, type ShapeInfo } from "../model.js"
import { lintElementOverlap, lintFontSize, lintSlideBounds, richTextSizes, richTextToPlain } from "../lint.js"
import { layoutTable } from "../table-grid.js"
import { entryLayout, resolveEntry } from "./fill-common.js"
import { PROMPT_BOX_PREFIX, blank, checkTable, coveringOverlaps, existingShapes, lintPlacement, nameMatches,
    overlapObstacles, plannedAtBack, plannedFrame, rotatedBox, specFrame, tableStyleId, textless } from "./elements.js"
import { slideAddrOf, type ElementPatch, type OpHandler, type PlanContext, type PlannedEdit,
    type SlidePlanEntry } from "./registry.js"

/**  an element type as el.set distinguishes it  */
type EditType = ShapeInfo["type"]

/**  every element type  */
const ALL: EditType[] = [ "placeholder", "textbox", "shape", "picture", "table", "chart", "connector", "group", "other" ]

/**  the existing element types each el.set field applies to  */
const EXISTING_TYPES: Record<keyof ElementPatch, EditType[]> = {
    text: [ "placeholder", "textbox", "shape" ],
    frame: ALL,
    fill: [ "placeholder", "textbox", "shape" ],
    transparency: [ "placeholder", "textbox", "shape" ],
    border: [ "placeholder", "textbox", "shape", "picture", "connector" ],
    borderPt: [ "placeholder", "textbox", "shape", "picture", "connector" ],
    fontColor: [ "placeholder", "textbox", "shape" ],
    altText: ALL,
    title: ALL,
    hyperlink: [ "placeholder", "textbox", "shape", "picture" ],
    image: [ "picture" ],
    cells: [ "table" ],
    addRows: [ "table" ],
    removeRows: [ "table" ],
    addCols: [ "table" ],
    removeCols: [ "table" ],
    style: [ "table" ],
    banding: [ "table" ],
    data: [ "chart" ],
    zOrder: ALL
}

/**  the planned element types each el.set field applies to  */
const PLANNED_TYPES: Record<keyof ElementPatch, ElementSpec["type"][]> = {
    text: [ "textbox", "shape" ],
    frame: [ "textbox", "shape", "table", "chart", "image" ],
    fill: [ "textbox", "shape" ],
    transparency: [ "textbox", "shape" ],
    border: [ "textbox", "shape", "connector" ],
    borderPt: [ "textbox", "shape", "connector" ],
    fontColor: [ "textbox", "shape" ],
    altText: [ "textbox", "shape", "table", "chart", "image", "connector" ],
    title: [ "textbox", "shape", "table", "chart", "image", "connector" ],
    hyperlink: [ "textbox", "shape", "image" ],
    image: [ "image" ],
    cells: [ "table" ],
    addRows: [ "table" ],
    removeRows: [ "table" ],
    addCols: [ "table" ],
    removeCols: [ "table" ],
    style: [ "table" ],
    banding: [ "table" ],
    data: [ "chart" ],
    zOrder: [ "textbox", "shape", "table", "chart", "image", "connector" ]
}

/**  preset geometries of lines and connectors (el.add draws a connector
     as a line autoshape)  */
const LINE_GEOMETRY = /^(line|straightConnector\d|bentConnector\d|curvedConnector\d)$/

/**  the given fields of an el.set  */
const fieldsOf = (patch: ElementPatch): (keyof ElementPatch)[] =>
    (Object.keys(patch) as (keyof ElementPatch)[]).filter((k) => patch[k] !== undefined)

/**  reject a field the element's type does not take  */
const checkFields = <T extends string>(name: string, type: T, fields: (keyof ElementPatch)[],
    allowed: Record<keyof ElementPatch, T[]>): void => {
    for (const field of fields)
        if (!allowed[field].includes(type))
            throw new PptcError("E_SCHEMA", `element '${name}' is a ${type} -- '${field}' applies to `
                + `${allowed[field].join(", ")} only`)
}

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
         evenly) row heights in inches, as the engine sizes them -- the
         frame follows their sums  */
    widths: number[]
    heights: number[]
}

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
 *  options, the cells (E_SCHEMA when an address is out of range, a row of
 *  a vertical or a column of a horizontal merge is removed, a row or
 *  column is inserted into one, or a cell covered by a merge is set).
 *
 *  @param model - the table model (changed in place)
 *  @param set - the el.set fields
 *  @param name - the element name for messages
 */
const applyTableEdit = (model: TableModel, set: ElementPatch, name: string): void => {
    const fail = (message: string): never => {
        throw new PptcError("E_SCHEMA", `table '${name}': ${message}`)
    }
    /*  a new frame scales the rows and columns first  */
    if (set.frame?.w !== undefined)
        model.widths = scaleTo(model.widths, set.frame.w)
    if (set.frame?.h !== undefined)
        model.heights = scaleTo(model.heights, set.frame.h)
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
        heights: new Array<number>(rows.length).fill((shape.frame?.h ?? 0) / Math.max(1, rows.length))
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
const patchTable = (spec: Extract<ElementSpec, { type: "table" }>, set: ElementPatch, name: string,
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

/**  what el.set `data` is checked against: the chart's type, its category
     count (null: none), whether its categories have several levels and
     how many series it has  */
interface ChartFacts {
    type: string
    categories: number | null
    multiLevel: boolean
    series: number
}

/**
 *  Check el.set `data` against a chart (E_SCHEMA when it does not fit):
 *  x/y data for a scatter or bubble chart, categories and values for the
 *  others, as many values per series as the chart has categories when it
 *  keeps them, no new categories for multi-level ones.
 *
 *  @param name - the element name for messages
 *  @param chart - the chart's facts
 *  @param data - the new data
 */
const checkChartData = (name: string, chart: ChartFacts, data: ChartDataPatch): void => {
    const fail = (message: string): never => {
        throw new PptcError("E_SCHEMA", `chart '${name}' ${message}`)
    }
    const kinds = chart.type.split("+")
    const xy = kinds.filter((k) => k === "scatter" || k === "bubble")
    if (xy.length > 0 && xy.length < kinds.length)
        fail(`combines ${chart.type} -- its data cannot be set, rebuild it (el.rm + el.add)`)
    if (chart.series === 0)
        fail("has no series to take the format from -- rebuild it (el.rm + el.add)")
    const bubble = kinds.includes("bubble")
    const xyData = data.series.some((s) => s.values === undefined)
    if (xy.length > 0 && !xyData)
        fail(`is a ${chart.type} chart -- give each series 'x' and 'y'${bubble ? " and 'size'" : ""}, no 'categories'`)
    if (xy.length === 0 && xyData)
        fail(`is a ${chart.type} chart -- give 'categories' and series 'values'`)
    if (bubble && data.series.some((s) => s.size === undefined))
        fail("is a bubble chart -- give each series 'size'")
    if (xy.length > 0 && !bubble && data.series.some((s) => s.size !== undefined))
        fail("is a scatter chart -- 'size' applies to bubble charts")
    if (xy.length > 0)
        return
    if (data.categories !== undefined && chart.multiLevel)
        fail("has multi-level categories, which el.set data cannot rewrite -- leave out 'categories' to keep them, "
            + "or rebuild the chart (el.rm + el.add)")
    const count = data.categories?.length ?? chart.categories
    if (count === null)
        fail("has no categories -- give 'categories'")
    data.series.forEach((s, i) => {
        if (s.values?.length !== count)
            fail(`series ${i} '${s.name}' has ${s.values?.length ?? 0} value(s), the chart has ${count} categor${count === 1 ? "y" : "ies"}`)
    })
}

/**  the facts of an existing chart after the el.set data planned for it
     so far, null when its data cannot be read  */
const chartFacts = (shape: ShapeInfo, edits: PlannedEdit[]): ChartFacts | null => {
    const chart: ChartInfo | undefined = shape.chart
    if (chart === undefined)
        return null
    const facts: ChartFacts = { type: chart.type, categories: chart.categories?.length ?? null,
        multiLevel: chart.multiLevel === true, series: chart.series.length }
    for (const edit of edits)
        if (edit.name === shape.name && edit.set.data !== undefined) {
            facts.categories = edit.set.data.categories?.length ?? facts.categories
            facts.series = edit.set.data.series.length
        }
    return facts
}

/**  patch the data of a planned chart: new categories (else its own) and
     series, checked as an el.add chart is  */
const patchChart = (spec: Extract<ElementSpec, { type: "chart" }>, data: ChartDataPatch, name: string): void => {
    checkChartData(name, { type: spec.data.type, categories: spec.data.categories?.length ?? null, multiLevel: false,
        series: spec.data.series.length }, data)
    if (data.series.some((s) => [ s.values, s.x, s.y, s.size ].some((v) => v?.includes(null) === true)))
        throw new PptcError("E_SCHEMA", `chart '${name}' is added in this document -- give its points as numbers `
            + "(an empty point, null, applies to an existing chart)")
    const parsed = ChartSchema.safeParse({ ...spec.data, ...(data.categories !== undefined && { categories: data.categories }),
        series: data.series })
    if (!parsed.success) {
        const issue = parsed.error.issues[0]
        throw new PptcError("E_SCHEMA", `chart '${name}': ${issue?.path.join(".") ?? ""} ${issue?.message ?? "invalid data"}`.trim())
    }
    spec.data = parsed.data
}

/**  rich text with every run in one color  */
const colored = (text: RichText, color: string): RichText =>
    typeof text === "string"
        ? text.split("\n").map((line) => ({ text: line, color }))
        : text.map((p): Paragraph => p.runs === undefined ? { ...p, color } : { ...p, runs: p.runs.map((r) => ({ ...r, color })) })

/**  patch the spec of an element planned earlier in the same document  */
const patchSpec = (spec: ElementSpec, set: ElementPatch, name: string, styles: DeckTableStyle[]): void => {
    checkFields(name, spec.type, fieldsOf(set), PLANNED_TYPES)
    if (set.frame?.w === 0 || set.frame?.h === 0)
        throw new PptcError("E_SCHEMA", `element '${name}' is a ${spec.type} -- a zero 'w' or 'h' `
            + "applies to existing lines and connectors only")
    if (spec.type !== "connector" && set.frame !== undefined)
        for (const [ key, value ] of Object.entries(set.frame))
            if (value !== undefined)
                (spec.frame as Record<string, number>)[key] = value
    if (set.altText !== undefined)
        spec.altText = set.altText
    if (set.title !== undefined)
        spec.title = set.title
    if (set.hyperlink !== undefined && (spec.type === "textbox" || spec.type === "shape" || spec.type === "image")) {
        if (set.hyperlink === "")
            delete spec.hyperlink
        else
            spec.hyperlink = set.hyperlink
    }
    switch (spec.type) {
        case "textbox":
        case "shape":
            if (set.text !== undefined)
                spec.text = set.text
            if (set.fill !== undefined)
                spec.fill = set.fill
            if (set.transparency !== undefined) {
                if (spec.fill === undefined)
                    throw new PptcError("E_SCHEMA", `element '${name}' has no fill -- give 'fill' with 'transparency'`)
                spec.transparency = set.transparency
            }
            if (set.border !== undefined)
                spec.border = set.border
            if (set.borderPt !== undefined)
                spec.borderPt = set.borderPt
            if (set.fontColor !== undefined && spec.type === "shape")
                spec.fontColor = set.fontColor
            else if (set.fontColor !== undefined && spec.type === "textbox")
                spec.text = colored(spec.text, set.fontColor)
            break
        case "connector":
            if (set.border !== undefined)
                spec.color = set.border
            if (set.borderPt !== undefined)
                spec.widthPt = set.borderPt
            break
        case "image":
            if (set.image !== undefined)
                spec.path = set.image
            break
        case "table":
            if ([ set.cells, set.addRows, set.removeRows, set.addCols, set.removeCols, set.style, set.banding ].some((f) => f !== undefined))
                patchTable(spec, set, name, styles)
            break
        case "chart":
            if (set.data !== undefined)
                patchChart(spec, set.data, name)
            break
        default:
            break
    }
}

/**  the frame patch of an existing element, complete (x, y, w, h) when
     the element inherits its frame -- from its layout placeholder, which
     the engine then writes into the slide. An element with a transform
     of its own (even a zero-height line) or one an earlier el.set gave
     takes the patch as it is.  */
const completeFrame = (ctx: PlanContext, entry: SlidePlanEntry, shape: ShapeInfo,
    patch: NonNullable<ElementPatch["frame"]>): NonNullable<ElementPatch["frame"]> => {
    if (shape.frame !== null || entry.edits.some((e) => e.name === shape.name && e.set.frame !== undefined))
        return patch
    const inherited = shape.placeholderIdx === null ? null
        : entryLayout(ctx, entry)?.placeholders.find((p) => p.idx === shape.placeholderIdx)?.frame ?? null
    const base: Partial<Frame> = inherited ?? {}
    const full = { x: patch.x ?? base.x, y: patch.y ?? base.y, w: patch.w ?? base.w, h: patch.h ?? base.h }
    if (full.x === undefined || full.y === undefined || full.w === undefined || full.h === undefined)
        throw new PptcError("E_SCHEMA", `element '${shape.name}' inherits its frame and the layout gives none -- `
            + "set x, y, w and h")
    return { ...patch, x: full.x, y: full.y, w: full.w, h: full.h }
}

/**  the shapes el.set can address on a slide: those of a kept slide, the
     placeholders of a slide added in this document (`PptcPh-<idx>`)  */
const editableShapes = (ctx: PlanContext, entry: SlidePlanEntry): ShapeInfo[] =>
    entry.source.kind === "self" ? existingShapes(ctx, entry)
        : (entryLayout(ctx, entry)?.placeholders ?? []).map((ph) => ({
            name: seedPlaceholderName(ph.idx), id: 0, type: "placeholder", placeholderIdx: ph.idx,
            placeholderKind: ph.kind, frame: null, text: null
        }))

/**  op handler: el.set  */
export const elSet: OpHandler<ElSetOp> = {
    name: "el.set",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const set = Object.fromEntries(Object.entries(op)
            .filter(([ key ]) => ![ "op", "slide", "name" ].includes(key))) as ElementPatch
        const slideAddr = slideAddrOf(ctx, entry)
        const prompt = op.name.startsWith(PROMPT_BOX_PREFIX)

        /*  the new text is rendered verbatim, so it gets the same
            readability lint as el.add (prompt boxes stay exempt)  */
        if (!prompt && op.text !== undefined) {
            const tooSmall = lintFontSize({ element: op.name }, richTextSizes(op.text), ctx.minFontPt, slideAddr)
            if (tooSmall !== null)
                ctx.plan.warnings.push(tooSmall)
        }

        /*  an element generated earlier in the same run: patch its spec  */
        const planned = entry.elements.find((e) => e.name !== null && nameMatches(e.name, op.name))
        if (planned !== undefined) {
            const panel = (planned.spec.type === "shape" || planned.spec.type === "textbox") && blank(planned.spec.text)
            patchSpec(planned.spec, set, op.name, ctx.deck.tableStyles ?? [])
            if (set.zOrder !== undefined)
                entry.zOrder.push({ target: planned, zOrder: set.zOrder, add: false })
            const frame = specFrame(planned.spec)
            if (set.frame !== undefined && !prompt && frame !== null && set.zOrder !== "back") {
                const overlap = lintElementOverlap(op.name, frame, overlapObstacles(ctx, entry, planned.name), slideAddr)
                if (overlap !== null)
                    ctx.plan.warnings.push(overlap)
            }
            /*  the moved element's edges against the template's guides
                (a planned connector takes no frame)  */
            if (set.frame !== undefined && !prompt && planned.spec.type !== "connector"
                && !(planned.spec.type === "shape" && planned.spec.shape === "line") && !plannedAtBack(entry, planned))
                lintPlacement(ctx, op.name, planned.spec.frame, slideAddr)
            /*  a panel that gets text: what lies over it hides that text  */
            if (panel && !prompt && frame !== null && !blank((planned.spec as { text?: RichText }).text)
                && !plannedAtBack(entry, planned))
                ctx.plan.warnings.push(...coveringOverlaps(ctx, entry, planned, op.name, frame, slideAddr))
            return
        }

        /*  otherwise the element must already exist on the slide  */
        const shapes = editableShapes(ctx, entry).filter((sh) => !entry.removeNames.includes(sh.name))
        const matches = shapes.filter((sh) => nameMatches(sh.name, op.name))
        if (matches.length === 0)
            throw new PptcError("E_ADDR_NOTFOUND",
                `slide has no element named '${op.name}'`,
                { available: shapes.map((sh) => sh.name) })
        if (matches.length > 1)
            throw new PptcError("E_ADDR_AMBIGUOUS",
                `'${op.name}' matches ${matches.length} elements`,
                { candidates: matches.map((sh) => sh.name) })
        const target = matches[0] as ShapeInfo
        /*  a slide number or date an earlier op turned off is gone  */
        if ((target.placeholderKind === "slideNumber" && entry.slideNumber === false)
            || (target.placeholderKind === "date" && entry.date === false))
            throw new PptcError("E_ADDR_NOTFOUND", `element '${target.name}' was removed by an earlier op `
                + `(slide.fill ${target.placeholderKind}: false)`)

        /*  a picture placeholder filled in this document is a picture  */
        const imageFill = entry.fills.find((f) => f.image !== undefined && f.phName === target.name)
        const type: EditType = imageFill !== undefined ? "picture"
            : target.type === "shape" && LINE_GEOMETRY.test(target.shape ?? "") ? "connector" : target.type
        if (set.image !== undefined && type === "placeholder" && target.placeholderKind === "picture")
            throw new PptcError("E_SCHEMA",
                `element '${target.name}' is an empty picture placeholder -- fill it with slide.fill 'image'`)
        checkFields(target.name, type, fieldsOf(set), EXISTING_TYPES)
        if (set.frame?.rotation !== undefined && [ "table", "chart", "other" ].includes(type))
            throw new PptcError("E_SCHEMA", `element '${target.name}' is a ${type} -- it cannot be rotated`)
        /*  only a line or connector may be flat (a horizontal or vertical one)  */
        if ((set.frame?.w === 0 || set.frame?.h === 0) && type !== "connector")
            throw new PptcError("E_SCHEMA", `element '${target.name}' is a ${type} -- a zero 'w' or 'h' `
                + "applies to lines and connectors only")

        /*  the image of a placeholder filled in this document is the fill's  */
        if (imageFill !== undefined && set.image !== undefined) {
            imageFill.image = set.image
            delete set.image
        }
        /*  rows or columns added or removed resize the table: its new
            frame is linted below, once  */
        const resized = type === "table"
            && [ set.addRows, set.removeRows, set.addCols, set.removeCols ].some((f) => f !== undefined)
        if (set.frame !== undefined) {
            set.frame = completeFrame(ctx, entry, target, set.frame)
            const before = plannedFrame(entry, target.name, target.frame)
            const f = { ...before, ...Object.fromEntries(Object.entries(set.frame).filter(([ , v ]) => v !== undefined)) }
            const frame = rotatedBox(f as Frame & { rotation?: number })
            if (!prompt && frame !== null && set.zOrder !== "back" && !resized) {
                const overlap = lintElementOverlap(target.name, frame, overlapObstacles(ctx, entry, target.name), slideAddr)
                if (overlap !== null)
                    ctx.plan.warnings.push(overlap)
            }
            /*  the moved element's edges against the template's guides --
                not a line or connector, nor one at the back  */
            if (!prompt && type !== "connector" && typeof f.x === "number" && typeof f.y === "number"
                && set.zOrder !== "back" && !plannedAtBack(entry, target.name) && !resized)
                lintPlacement(ctx, target.name, f as Frame & { rotation?: number }, slideAddr)
        }
        /*  a transparency applies to a solid fill: the new one, one an
            earlier el.set gave, or the element's own  */
        if (set.transparency !== undefined && set.fill === undefined && target.fill === undefined
            && !entry.edits.some((e) => e.name === target.name && e.set.fill !== undefined))
            throw new PptcError("E_SCHEMA", `element '${target.name}' has no solid fill of its own -- `
                + "give 'fill' with 'transparency'")
        if (type === "table") {
            const model = tableModel(target, entry.edits)
            applyTableEdit(model, set, target.name)
            const at = plannedFrame(entry, target.name, target.frame)
            if (resized && at !== null) {
                /*  the frame follows the rows and columns: the placement
                    lints of a moved element, and the slide's bounds  */
                const sum = (sizes: number[]): number => sizes.reduce((a, b) => a + b, 0)
                const frame = { x: set.frame?.x ?? at.x, y: set.frame?.y ?? at.y, w: sum(model.widths), h: sum(model.heights) }
                const back = set.zOrder === "back" || (set.zOrder === undefined && plannedAtBack(entry, target.name))
                if (!back) {
                    const overlap = lintElementOverlap(target.name, frame, overlapObstacles(ctx, entry, target.name), slideAddr)
                    if (overlap !== null)
                        ctx.plan.warnings.push(overlap)
                    lintPlacement(ctx, target.name, frame, slideAddr)
                }
                const outside = lintSlideBounds(target.name, frame, ctx.deck.slideSize, slideAddr)
                if (outside !== null)
                    ctx.plan.warnings.push(outside)
            }
        }
        if (set.style !== undefined)
            set.style = tableStyleId(set.style, target.name, ctx.deck.tableStyles ?? [])
        if (set.data !== undefined) {
            const facts = chartFacts(target, entry.edits)
            if (facts === null)
                throw new PptcError("E_SCHEMA", `chart '${target.name}' has no data pptc can read (a missing or `
                    + "malformed chart part) -- rebuild it (el.rm + el.add)")
            checkChartData(target.name, facts, set.data)
        }
        if (set.text !== undefined && (target.placeholderKind === "title" || target.placeholderIdx === 0))
            entry.title = richTextToPlain(set.text).join(" ")
        /*  the stacking order changes in op order, after the elements
            the document adds are in place  */
        if (set.zOrder !== undefined) {
            entry.zOrder.push({ target: target.name, zOrder: set.zOrder, add: false })
            delete set.zOrder
        }
        const panel = textless(entry, target)
        if (fieldsOf(set).length > 0)
            entry.edits.push({ name: target.name, set })
        /*  a panel that gets text: what lies over it hides that text  */
        if (panel && !prompt && !textless(entry, target) && !plannedAtBack(entry, target.name)) {
            const frame = plannedFrame(entry, target.name, target.frame)
            if (frame !== null)
                ctx.plan.warnings.push(...coveringOverlaps(ctx, entry, target.name, target.name, frame, slideAddr))
        }
    }
}
