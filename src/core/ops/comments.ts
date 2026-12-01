/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/comments: plan transformer of `comment.add` -- a review
**  comment (PowerPoint's modern, threaded comments) or a reply to one of
**  the slide's comments, filed on the plan entry in op order. A reply
**  names its comment by its index as `state` lists the slide's comments,
**  the comments the document added before counting on; a slide with
**  classic comments (PowerPoint 2019 and earlier) takes none.
*/

import { PptcError } from "../../infra/errors.js"
import type { CommentAddOp } from "../../schema/ops.js"
import { resolveEntry } from "./fill-common.js"
import type { OpHandler } from "./registry.js"

/**
 *  The initials of a name: the first letter of each word (at most three),
 *  upper case.
 *
 *  @param name - the author's name
 *  @returns the initials
 */
export const initialsOf = (name: string): string =>
    name.trim().split(/\s+/).map((w) => [ ...w ][0] ?? "").join("").slice(0, 3).toUpperCase()

/**  op handler: comment.add  */
export const commentAdd: OpHandler<CommentAddOp> = {
    name: "comment.add",
    plan(ctx, op): void {
        const entry = resolveEntry(ctx, op.slide)
        const part = entry.source.kind === "self" ? entry.source.part : null
        const existing = part === null ? [] : ctx.deck.slides.find((s) => s.part === part)?.comments ?? []
        if (existing.some((c) => c.legacy === true))
            throw new PptcError("E_SCHEMA", "the slide carries classic comments (PowerPoint 2019 and earlier) -- pptc adds "
                + "modern comments only: open and save the deck in a current PowerPoint, which converts them, then add the comment")
        if (op.replyTo !== undefined) {
            const count = existing.length + entry.comments.filter((c) => c.replyTo === null).length
            if (op.replyTo >= count)
                throw new PptcError("E_ADDR_NOTFOUND", `the slide has ${count} comment(s) -- 'replyTo' is the 0-based index of `
                    + "one of them, as 'state' lists the slide's comments", { comments: count })
        }
        entry.comments.push({ author: op.author.trim(), initials: op.initials ?? initialsOf(op.author), text: op.text,
            replyTo: op.replyTo ?? null })
    }
}
