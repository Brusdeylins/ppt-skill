/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/slide-edit: plan transformers for the slide-level edit ops --
**  slide.fill (content, layout), slide.rm, slide.move and slide.copy
**  (structure).
*/

import { PptcError } from "../../infra/errors.js"
import type { SlideFillOp, Op } from "../../schema/ops.js"
import { registerRef, type OpHandler } from "./registry.js"
import { planFill, resolveEntry } from "./fill-common.js"
import { joinNeighbour } from "./sections.js"
import { planRelayout } from "./relayout.js"
import { resolveLayout } from "./slide-add.js"

/**  op handler: slide.fill -- a layout change first, then the fills,
     which address the new layout  */
export const slideFill: OpHandler<SlideFillOp> = {
    name: "slide.fill",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        /*  a layout change re-bases the slide as it came: not after a
            regroup of the document  */
        if (op.layout !== undefined && entry.regrouped.length > 0)
            throw new PptcError("E_SCHEMA", `the slide was regrouped by op ${entry.regrouped[0]?.op ?? 0} (el.group / el.ungroup) `
                + "of this document -- change its layout in an apply before the regroup, or in the next one")
        if (op.layout !== undefined)
            planRelayout(ctx, entry, resolveLayout(ctx, op.layout, ctx.deckLayouts))
        planFill(ctx, entry, op)
    }
}

/**  op handler: slide.rm  */
export const slideRm: OpHandler<Extract<Op, { op: "slide.rm" }>> = {
    name: "slide.rm",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        ctx.plan.entries.splice(ctx.plan.entries.indexOf(entry), 1)
        for (const [name, ref] of ctx.plan.refs)
            if (ref === entry)
                ctx.plan.refs.delete(name)
    }
}

/**  op handler: slide.move  */
export const slideMove: OpHandler<Extract<Op, { op: "slide.move" }>> = {
    name: "slide.move",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        if (op.to >= ctx.plan.entries.length)
            throw new PptcError("E_ADDR_NOTFOUND",
                `move target ${op.to} out of range (0-${ctx.plan.entries.length - 1})`)
        ctx.plan.entries.splice(ctx.plan.entries.indexOf(entry), 1)
        ctx.plan.entries.splice(op.to, 0, entry)
        joinNeighbour(ctx, entry)
    }
}

/**  op handler: slide.copy  */
export const slideCopy: OpHandler<Extract<Op, { op: "slide.copy" }>> = {
    name: "slide.copy",
    plan(ctx, op): void {
        const source = resolveEntry(ctx, op.slide)
        /*  deep-copy the planned work: a later op on the copy must not
            reach the original's planned elements through aliasing  */
        const copy = source.copy(ctx.nextVirtualId--)
        ctx.plan.entries.splice(ctx.plan.entries.indexOf(source) + 1, 0, copy)
        registerRef(ctx, op.ref, copy)
    }
}
