/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/el-set-chart: el.set `data` on charts -- checked against the
**  data an existing chart caches (after the el.set data planned for it),
**  patched into a chart planned in the document.
*/

import { PptcError } from "../../infra/errors.js"
import { ChartSchema, type ChartDataPatch, type ElementSpec } from "../../schema/payloads.js"
import type { ChartInfo, ShapeInfo } from "../model.js"
import type { PlannedEdit } from "./registry.js"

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
export const checkChartData = (name: string, chart: ChartFacts, data: ChartDataPatch): void => {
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
export const chartFacts = (shape: ShapeInfo, edits: PlannedEdit[]): ChartFacts | null => {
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
export const patchChart = (spec: Extract<ElementSpec, { type: "chart" }>, data: ChartDataPatch, name: string): void => {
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
