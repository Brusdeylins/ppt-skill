/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Unit: the text capacity of a placeholder takes the font size its
**  layout gives it (its own list style before the master's text styles),
**  and the overflow lint measures text with explicit font sizes in lines
**  of that size.
*/

import { describe, expect, it } from "vitest"
import path from "node:path"
import { fileURLToPath } from "node:url"
import { DeckArchive, readTemplateInfo } from "../../src/engine/reader.js"
import { estimateCapacity } from "../../src/core/describe/capacity.js"
import { lintPlaceholderText } from "../../src/core/lint.js"
import type { Placeholder } from "../../src/core/model.js"

const FIXTURE = path.join(path.dirname(fileURLToPath(import.meta.url)), "..", "fixtures", "neutral-template.pptx")
const SLIDE = { id: 256, index: 0, title: null }

describe("placeholder capacity", () => {
    it("takes the layout placeholder's own first-level size, else the master's", async () => {
        const info = await readTemplateInfo(await DeckArchive.open(FIXTURE))
        const sizes = (name: string): (number | undefined)[] =>
            (info.layouts.find((l) => l.name === name)?.placeholders ?? []).map((p) => p.capacity?.fontSizePt)
        /*  the caption layouts set 20 pt titles and 14 pt captions in their list styles  */
        expect(sizes("Content with Caption")).toEqual([ 20, 32, 14 ])
        expect(sizes("PICTURE")).toEqual([ 20, undefined, 14 ])
        /*  the content layout inherits the master's sizes  */
        expect(sizes("CONTENT")).toEqual([ 44, 32 ])
    })

    it("measures text with an explicit size in lines of that size", () => {
        const frame = { x: 0, y: 0, w: 6, h: 2 }
        const ph: Placeholder = { idx: 1, kind: "body", name: "Body", frame, capacity: estimateCapacity(frame, 18) }
        expect(ph.capacity?.lines).toBe(5)
        const plain = [ "One", "Two", "Three" ].map((text) => ({ text }))
        expect(lintPlaceholderText(plain, ph, SLIDE)).toBeNull()
        expect(lintPlaceholderText("One\nTwo\nThree", ph, SLIDE)).toBeNull()
        /*  the same three lines at 40 pt need more than twice the height  */
        const big = lintPlaceholderText(plain.map((p) => ({ ...p, size: 40 })), ph, SLIDE)
        expect(big).toMatchObject({ code: "W_TEXT_OVERFLOW", estimatedLines: 7, maxLines: 5 })
        expect(lintPlaceholderText([ { runs: [ { text: "One" }, { text: " big", size: 40 } ] }, { text: "Two" } ], ph, SLIDE))
            .toBeNull()
        /*  a long run at a big size wraps sooner  */
        expect(lintPlaceholderText([ { text: "x".repeat(60), size: 40 } ], ph, SLIDE)).toMatchObject({ code: "W_TEXT_OVERFLOW" })
        expect(lintPlaceholderText([ { text: "x".repeat(60) } ], ph, SLIDE)).toBeNull()
    })
})
