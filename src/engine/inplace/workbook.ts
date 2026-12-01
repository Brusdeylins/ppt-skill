/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/inplace/workbook: the cells of a chart's embedded workbook
**  rewritten for el.set `data` -- series names, categories and values on
**  the sheet the chart's formulas name, its shared strings, dimension and
**  the table over the data -- so PowerPoint's "Edit Data in Excel" shows
**  what the chart shows. Every other cell, sheet and part stays, but for a
**  table part no sheet lists (the generator's, dropped here and at
**  generation).
*/

import JSZip from "jszip"
import type { Document, Element } from "@xmldom/xmldom"
import { type Rel, findPart, partText, readRels, relsPartOf, removeParts } from "../parts.js"
import { NS_R, childrenNS, parseXml, serializeXml } from "../xml.js"

/**  the SpreadsheetML main namespace  */
const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

/**
 *  The 0-based index of a column name (`A` is 0, `AA` is 26).
 *
 *  @param letters - the column letters
 *  @returns the column index
 */
export const colIndex = (letters: string): number =>
    letters.toUpperCase().split("").reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1

/**
 *  The column name of a 0-based column index.
 *
 *  @param index - the column index
 *  @returns the column letters
 */
export const colLetters = (index: number): string => {
    let s = ""
    for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26))
        s = String.fromCharCode(65 + (n - 1) % 26) + s
    return s
}

/**  a cell range: columns 0-based, rows 1-based, inclusive  */
export interface Box { c1: number, r1: number, c2: number, r2: number }

/**  the cell changes of one sheet: what to write, what to empty, and the
     data block before and after (a table over the old block follows it)  */
export interface SheetEdit {
    /**  the sheet name the chart's formulas use  */
    sheet: string
    writes: { col: number, row: number, value: string | number }[]
    clear: { col: number, row: number }[]
    before: Box
    after: Box
}

/**  the direct children of an element in the SpreadsheetML namespace  */
const kids = (parent: Element | null, local: string): Element[] => childrenNS(parent, NS_MAIN, local)

/**  every descendant in the SpreadsheetML namespace with a local name  */
const all = (scope: Document | Element, local: string): Element[] => {
    const list = scope.getElementsByTagNameNS(NS_MAIN, local)
    const out: Element[] = []
    for (let i = 0; i < list.length; i++)
        out.push(list.item(i) as Element)
    return out
}

/**  a new element in the SpreadsheetML namespace, with the prefix the
     document uses  */
const create = (doc: Document, local: string): Element => {
    const prefix = doc.documentElement?.prefix ?? null
    return doc.createElementNS(NS_MAIN, prefix === null || prefix === "" ? local : `${prefix}:${local}`)
}

/**  a cell reference (`B12`), null when it is none  */
const parseCell = (ref: string): { col: number, row: number } | null => {
    const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref.trim())
    return m === null ? null : { col: colIndex(m[1] as string), row: Number(m[2]) }
}

/**  a range reference (`A1:C4`, a stray character dropped), null when it
     is none  */
const parseBox = (ref: string): Box | null => {
    const [ a, b ] = ref.replace(/[^A-Za-z0-9:$]/g, "").split(":")
    const p = parseCell(a ?? "")
    const q = parseCell(b ?? a ?? "")
    return p === null || q === null ? null
        : { c1: Math.min(p.col, q.col), r1: Math.min(p.row, q.row), c2: Math.max(p.col, q.col), r2: Math.max(p.row, q.row) }
}

/**  a range as a reference  */
const boxRef = (box: Box): string =>
    `${colLetters(box.c1)}${box.r1}:${colLetters(box.c2)}${box.r2}`

/**  whether a range lies inside another  */
const inside = (a: Box, b: Box): boolean =>
    a.c1 >= b.c1 && a.r1 >= b.r1 && a.c2 <= b.c2 && a.r2 <= b.r2

/**  the plain text of a shared string or inline string (`t` runs)  */
const stringText = (si: Element): string =>
    all(si, "t").filter((t) => (t.parentNode as Element | null)?.localName !== "rPh").map((t) => t.textContent ?? "").join("")

/**  the shared strings of a workbook: their texts, the index of each
     plain one, and how to add one  */
class SharedStrings {
    readonly texts: string[]
    private readonly index = new Map<string, number>()
    constructor(readonly doc: Document) {
        const items = kids(doc.documentElement, "si")
        this.texts = items.map(stringText)
        items.forEach((si, i) => {
            const t = kids(si, "t")
            if (t.length === 1 && si.childNodes.length === 1 && !this.index.has(this.texts[i] as string))
                this.index.set(this.texts[i] as string, i)
        })
    }

    /**  the index of a string, appended when the table lacks it  */
    add(text: string): number {
        const found = this.index.get(text)
        if (found !== undefined)
            return found
        const doc = this.doc
        const si = create(doc, "si")
        const t = create(doc, "t")
        if (text !== text.trim() || text === "")
            t.setAttribute("xml:space", "preserve")
        t.textContent = text
        si.appendChild(t)
        doc.documentElement?.appendChild(si)
        this.texts.push(text)
        this.index.set(text, this.texts.length - 1)
        return this.texts.length - 1
    }
}

/**  the text a cell shows (strings resolved), "" when it is empty  */
const cellText = (c: Element | undefined, sst: SharedStrings | null): string => {
    if (c === undefined)
        return ""
    const t = c.getAttribute("t")
    const v = kids(c, "v")[0]?.textContent ?? ""
    if (t === "s")
        return sst?.texts[Number(v)] ?? ""
    if (t === "inlineStr")
        return kids(c, "is").map(stringText).join("")
    return v
}

/**  the relationship target of a part by kind  */
const relOf = async (zip: JSZip, owner: string, kind: string): Promise<string | null> =>
    (await readRels(zip, owner)).find((r) => r.kind === kind && r.target !== null)?.target ?? null

/**
 *  Drop the shared strings no cell of the workbook references any more
 *  (the old names and categories an edit replaced) and renumber the
 *  string cells of every sheet; `count` and `uniqueCount` follow.
 *
 *  @param zip - the workbook package
 *  @param wbRels - the workbook's relationships
 *  @param edited - the part of the sheet the edit changed
 *  @param sheet - that sheet's DOM
 *  @param sst - the shared strings (changed in place)
 *  @param write - writes a changed part
 *  @returns false when a sheet cannot be read (nothing changed then)
 */
const compactStrings = async (zip: JSZip, wbRels: { kind: string, target: string | null }[], edited: string,
    sheet: Document, sst: SharedStrings, write: (part: string, doc: Document) => void): Promise<boolean> => {
    const sheets: { part: string, doc: Document }[] = []
    for (const rel of wbRels.filter((r) => r.kind === "worksheet" && r.target !== null)) {
        const part = rel.target as string
        if (part === edited) {
            sheets.push({ part, doc: sheet })
            continue
        }
        if (findPart(zip, part) === null)
            continue
        try {
            sheets.push({ part, doc: parseXml(await partText(zip, part)) })
        }
        catch {
            return false
        }
    }
    const refs = sheets.flatMap(({ part, doc }) => all(doc, "c").filter((c) => c.getAttribute("t") === "s")
        .map((c) => ({ part, v: kids(c, "v")[0] })))
    const used = new Set(refs.map((r) => Number(r.v?.textContent ?? "")))
    const items = kids(sst.doc.documentElement, "si")
    if ([ ...used ].some((i) => !Number.isInteger(i) || i < 0 || i >= items.length))
        return false
    const renumber = new Map<number, number>()
    items.forEach((si, i) => {
        if (used.has(i))
            renumber.set(i, renumber.size)
        else
            si.parentNode?.removeChild(si)
    })
    const changed = new Set<string>()
    for (const { part, v } of refs) {
        const old = Number(v?.textContent ?? "")
        const now = renumber.get(old)
        if (v !== undefined && now !== undefined && now !== old) {
            v.textContent = String(now)
            changed.add(part)
        }
    }
    for (const { part, doc } of sheets)
        if (changed.has(part))
            write(part, doc)
    const root = sst.doc.documentElement as Element
    root.setAttribute("count", String(refs.length))
    root.setAttribute("uniqueCount", String(renumber.size))
    return true
}

/**
 *  Drop the table parts no sheet lists in its `tableParts`: PptxGenJS
 *  writes one per chart workbook, related from the sheet but never listed,
 *  its range with a stray apostrophe (`A1:B3'`) -- a table Excel does not
 *  know. Its relationship (the sheet's rels part, when nothing else is
 *  left in it), the part and its content type go; a table a sheet lists
 *  stays as it is.
 *
 *  @param zip - the workbook package (changed in place)
 *  @param wbRels - the workbook's relationships
 *  @returns whether a table part went
 */
const dropOrphanTables = async (zip: JSZip, wbRels: { kind: string, target: string | null }[]): Promise<boolean> => {
    const listed = new Set<string>()
    const orphans: { rels: Rel[], rel: Rel, sheet: string }[] = []
    for (const part of wbRels.filter((r) => r.kind === "worksheet" && r.target !== null).map((r) => r.target as string)) {
        if (findPart(zip, part) === null)
            continue
        const rels = await readRels(zip, part)
        const tables = rels.filter((r) => r.kind === "table" && r.target !== null)
        if (tables.length === 0)
            continue
        const ids = new Set(all(parseXml(await partText(zip, part)), "tablePart")
            .map((t) => t.getAttributeNS(NS_R, "id") ?? t.getAttribute("r:id") ?? ""))
        for (const rel of tables)
            if (ids.has(rel.id))
                listed.add((rel.target as string).toLowerCase())
            else
                orphans.push({ rels, rel, sheet: part })
    }
    if (orphans.length === 0)
        return false
    const emptied: string[] = []
    for (const { rels, rel, sheet } of orphans) {
        rel.el.parentNode?.removeChild(rel.el)
        const relsPart = findPart(zip, relsPartOf(sheet)) ?? relsPartOf(sheet)
        if (rels.every((r) => r.el.parentNode === null)) {
            zip.remove(relsPart)
            emptied.push(relsPart)
        }
        else
            zip.file(relsPart, serializeXml(rel.el.ownerDocument as Document), { date: zip.file(relsPart)?.date ?? new Date(0) })
    }
    const gone = [ ...new Set(orphans.map((o) => o.rel.target as string)) ].filter((t) => !listed.has(t.toLowerCase()))
    await removeParts(zip, gone)

    /*  a folder entry left empty goes with its parts  */
    for (const dir of new Set([ ...gone, ...emptied ].map((t) => t.replace(/[^/]*$/, ""))))
        if (zip.files[dir]?.dir === true && !Object.keys(zip.files).some((f) => f.startsWith(dir) && f !== dir))
            zip.remove(dir)
    return true
}

/**
 *  Clean a chart workbook the generator wrote: its unlisted table parts go
 *  (`dropOrphanTables`), so every workbook pptc writes opens in Excel as
 *  PowerPoint's "Edit Data" shows it.
 *
 *  @param bytes - the workbook package
 *  @returns the cleaned package, null when there was nothing to clean (or
 *           it is no workbook)
 */
export const cleanWorkbook = async (bytes: Uint8Array): Promise<Buffer | null> => {
    let zip: JSZip
    try {
        zip = await JSZip.loadAsync(bytes)
    }
    catch {
        return null
    }
    const wbPart = await relOf(zip, "", "officeDocument")
    if (wbPart === null || findPart(zip, wbPart) === null)
        return null
    if (!await dropOrphanTables(zip, await readRels(zip, wbPart)))
        return null
    return await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" })
}

/**
 *  Rewrite the data cells of an embedded workbook.
 *
 *  @param bytes - the workbook package
 *  @param edit - the cell changes of the chart's sheet
 *  @returns the rewritten workbook package
 *  @throws Error naming why the workbook cannot be edited (no workbook,
 *          no such sheet, cells without references)
 */
export const editWorkbook = async (bytes: Buffer, edit: SheetEdit): Promise<Buffer> => {
    let zip: JSZip
    try {
        zip = await JSZip.loadAsync(bytes)
    }
    catch {
        throw new Error("is no Office Open XML workbook")
    }
    const write = (part: string, doc: Document): void => {
        const name = findPart(zip, part) ?? part
        zip.file(name, serializeXml(doc), { date: zip.file(name)?.date ?? new Date(0) })
    }
    const wbPart = await relOf(zip, "", "officeDocument")
    if (wbPart === null || findPart(zip, wbPart) === null)
        throw new Error("has no workbook part")
    const wb = parseXml(await partText(zip, wbPart))
    const wbRels = await readRels(zip, wbPart)
    const sheetEl = all(wb, "sheet").find((s) => (s.getAttribute("name") ?? "").toLowerCase() === edit.sheet.toLowerCase())
    const rid = sheetEl?.getAttributeNS(NS_R, "id") ?? sheetEl?.getAttribute("r:id") ?? null
    const sheetPart = wbRels.find((r) => r.id === rid)?.target ?? null
    if (sheetPart === null || findPart(zip, sheetPart) === null)
        throw new Error(`has no sheet '${edit.sheet}'`)
    const sheet = parseXml(await partText(zip, sheetPart))
    const sheetData = all(sheet, "sheetData")[0]
    if (sheetData === undefined)
        throw new Error(`has no cell data on sheet '${edit.sheet}'`)
    const sstPart = wbRels.find((r) => r.kind === "sharedStrings" && r.target !== null)?.target ?? null
    const sst = sstPart !== null && findPart(zip, sstPart) !== null ? new SharedStrings(parseXml(await partText(zip, sstPart))) : null

    /*  the cells and rows by position; a cell or row without a reference
        is beyond what pptc edits  */
    const rows = new Map<number, Element>()
    const cells = new Map<string, Element>()
    for (const row of kids(sheetData, "row")) {
        const r = Number(row.getAttribute("r") ?? "")
        if (!Number.isInteger(r) || r < 1)
            throw new Error("has rows without a row number")
        rows.set(r, row)
        for (const c of kids(row, "c")) {
            const at = parseCell(c.getAttribute("r") ?? "")
            if (at === null || at.row !== r)
                throw new Error("has cells without a reference")
            cells.set(`${at.col},${at.row}`, c)
        }
    }
    const styles = new Map([ ...cells ].map(([ key, c ]) => [ key, c.getAttribute("s") ]))
    /*  a new cell takes the style of the nearest cell above it, else of
        the nearest one to its left  */
    const styleFor = (col: number, row: number): string | null => {
        for (let r = row; r >= 1; r--) {
            const s = styles.get(`${col},${r}`)
            if (s !== undefined)
                return s
        }
        for (let c = col - 1; c >= 0; c--) {
            const s = styles.get(`${c},${row}`)
            if (s !== undefined)
                return s
        }
        return null
    }
    let formulas = false
    let sharedRefs = 0
    const touched = new Set<Element>()

    for (const { col, row } of edit.clear) {
        const c = cells.get(`${col},${row}`)
        if (c === undefined)
            continue
        formulas ||= kids(c, "f").length > 0
        if (c.getAttribute("t") === "s")
            sharedRefs--
        touched.add(c.parentNode as Element)
        c.parentNode?.removeChild(c)
        cells.delete(`${col},${row}`)
    }
    for (const { col, row, value } of edit.writes) {
        let r = rows.get(row)
        if (r === undefined) {
            r = create(sheet, "row")
            r.setAttribute("r", String(row))
            sheetData.insertBefore(r, [ ...rows ].filter(([ n ]) => n > row).sort((a, b) => a[0] - b[0])[0]?.[1] ?? null)
            rows.set(row, r)
        }
        touched.add(r)
        let c = cells.get(`${col},${row}`)
        if (c === undefined) {
            c = create(sheet, "c")
            c.setAttribute("r", `${colLetters(col)}${row}`)
            const s = styleFor(col, row)
            if (s !== null)
                c.setAttribute("s", s)
            const next = kids(r, "c").find((other) => (parseCell(other.getAttribute("r") ?? "")?.col ?? -1) > col) ?? null
            r.insertBefore(c, next)
            cells.set(`${col},${row}`, c)
        }
        formulas ||= kids(c, "f").length > 0
        if (c.getAttribute("t") === "s")
            sharedRefs--
        for (const child of [ ...kids(c, "f"), ...kids(c, "v"), ...kids(c, "is") ])
            c.removeChild(child)
        c.removeAttribute("t")
        const v = create(sheet, "v")
        if (typeof value === "number")
            v.textContent = String(value)
        else if (sst !== null) {
            c.setAttribute("t", "s")
            v.textContent = String(sst.add(value))
            sharedRefs++
        }
        else {
            c.setAttribute("t", "inlineStr")
            const is = create(sheet, "is")
            const t = create(sheet, "t")
            t.textContent = value
            if (value !== value.trim())
                t.setAttribute("xml:space", "preserve")
            is.appendChild(t)
            c.appendChild(is)
            continue
        }
        c.insertBefore(v, kids(c, "extLst")[0] ?? null)
    }

    /*  rows the edit emptied go (unless they carry a format of their own);
        the span hints of the touched rows are dropped (optional)  */
    for (const r of touched) {
        r.removeAttribute("spans")
        const own = Array.from({ length: r.attributes.length }, (_, i) => r.attributes.item(i)?.name ?? "")
            .filter((a) => a !== "r" && !a.endsWith("dyDescent"))
        if (kids(r, "c").length === 0 && own.length === 0 && r.childNodes.length === 0) {
            sheetData.removeChild(r)
            rows.delete(Number(r.getAttribute("r")))
        }
    }

    /*  the used range  */
    const used = [ ...cells.keys() ].map((k) => k.split(",").map(Number) as [ number, number ])
    const dimension = all(sheet, "dimension")[0]
    if (dimension !== undefined && used.length > 0)
        dimension.setAttribute("ref", boxRef({ c1: Math.min(...used.map((u) => u[0])), r1: Math.min(...used.map((u) => u[1])),
            c2: Math.max(...used.map((u) => u[0])), r2: Math.max(...used.map((u) => u[1])) }))
    write(sheetPart, sheet)
    await dropOrphanTables(zip, wbRels)

    /*  a table over the old data block covers the new one; its column
        names follow the header cells  */
    for (const rel of (await readRels(zip, sheetPart)).filter((r) => r.kind === "table" && r.target !== null)) {
        const part = rel.target as string
        if (findPart(zip, part) === null)
            continue
        const table = parseXml(await partText(zip, part))
        const root = table.documentElement
        const box = root === null ? null : parseBox(root.getAttribute("ref") ?? "")
        if (root === null || box === null || Number(root.getAttribute("totalsRowCount") ?? "0") > 0 || !inside(edit.before, box))
            continue
        const same = box.c1 === edit.before.c1 && box.r1 === edit.before.r1 && box.c2 === edit.before.c2 && box.r2 === edit.before.r2
        const next: Box = same ? edit.after : { c1: Math.min(box.c1, edit.after.c1), r1: Math.min(box.r1, edit.after.r1),
            c2: Math.max(box.c2, edit.after.c2), r2: Math.max(box.r2, edit.after.r2) }
        root.setAttribute("ref", boxRef(next))
        for (const filter of kids(root, "autoFilter"))
            filter.setAttribute("ref", boxRef(next))
        const columns = kids(root, "tableColumns")[0]
        if (columns !== undefined) {
            const old = kids(columns, "tableColumn")
            const header = root.getAttribute("headerRowCount") !== "0"
            const ids = old.map((c) => Number(c.getAttribute("id") ?? "0")).filter(Number.isFinite)
            let nextId = Math.max(0, ...ids) + 1
            const taken = new Set<string>()
            for (let i = 0; i <= next.c2 - next.c1; i++) {
                let el = old[i]
                if (el === undefined) {
                    el = create(table, "tableColumn")
                    el.setAttribute("id", String(nextId++))
                    columns.appendChild(el)
                }
                const text = header ? cellText(cells.get(`${next.c1 + i},${next.r1}`), sst).trim() : ""
                const base = text !== "" ? text : el.getAttribute("name") ?? `Column${i + 1}`
                let name = base
                for (let k = 2; taken.has(name.toLowerCase()); k++)
                    name = `${base}${k}`
                taken.add(name.toLowerCase())
                el.setAttribute("name", name)
            }
            for (const el of old.slice(next.c2 - next.c1 + 1))
                columns.removeChild(el)
            columns.setAttribute("count", String(next.c2 - next.c1 + 1))
        }
        write(part, table)
    }

    if (sst !== null && sstPart !== null) {
        const root = sst.doc.documentElement as Element
        if (!await compactStrings(zip, wbRels, sheetPart, sheet, sst, write)) {
            const count = Number(root.getAttribute("count") ?? "")
            if (Number.isInteger(count))
                root.setAttribute("count", String(Math.max(0, count + sharedRefs)))
            root.setAttribute("uniqueCount", String(kids(root, "si").length))
        }
        write(sstPart, sst.doc)
    }

    /*  a calculation chain naming a formula cell the edit overwrote would
        need Excel's repair: it goes (Excel rebuilds it)  */
    const chain = formulas ? wbRels.find((r) => r.kind === "calcChain" && r.target !== null) : undefined
    if (chain !== undefined) {
        chain.el.parentNode?.removeChild(chain.el)
        const relsPart = findPart(zip, relsPartOf(wbPart))
        if (relsPart !== null)
            write(relsPart, chain.el.ownerDocument as Document)
        await removeParts(zip, [ chain.target as string ])
    }
    return await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" })
}
