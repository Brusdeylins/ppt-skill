/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  Contract: the explainer documentation stays in sync with anim.explain.
**  The skill (SKILL.md) and its reference (explainer-animations.md) name
**  every action and option of the richer explainers -- send, arrive, dim,
**  undim, ease, the ring helper PptcRipple, a show or hide item with an
**  effect of its own --, and the reference and `pptc help anim` list
**  exactly the keys the schema takes in `defaults.send` and
**  `defaults.dim`. Doc drift is a failing test, not a hope.
*/

import { describe, expect, it } from "vitest"
import { readFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"
import type { z } from "zod"
import { helpFor } from "../../src/cli/help.js"
import { ExplainDefaultsSchema } from "../../src/schema/payloads.js"

const here = path.dirname(fileURLToPath(import.meta.url))
const skill = path.join(here, "..", "..", "plugin", "skills", "ppt")
const docs = {
    "SKILL.md": readFileSync(path.join(skill, "SKILL.md"), "utf8"),
    "explainer-animations.md": readFileSync(path.join(skill, "references", "explainer-animations.md"), "utf8")
}

/**  the keys of an optional object schema, its nested objects' keys
     after them  */
const keysOf = (schema: z.ZodType): string[] => {
    const inner = (schema as unknown as { unwrap?: () => z.ZodType }).unwrap?.() ?? schema
    const shape = (inner as unknown as { shape?: Record<string, z.ZodType> }).shape ?? {}
    return Object.entries(shape).flatMap(([ key, value ]) => {
        const nested = keysOf(value)
        return [ key, ...nested.length > 0 && key === "ripple" ? nested : [] ]
    })
}

/**  the words of a documented `{ ... }` key list  */
const words = (list: string): string[] => [ ...list.matchAll(/[a-z]+/g) ].map((m) => m[0])

describe("explainer documentation contract", () => {
    it("the skill and its reference name send, arrive, dim, undim, ease, PptcRipple and an item's own effect", () => {
        for (const [ name, text ] of Object.entries(docs)) {
            for (const word of [ "`send`", "arrive", "`dim`", "undim", "ease", "PptcRipple", "\"linear\"" ])
                expect(text, `${name}: ${word}`).toContain(word)
            expect(text, `${name}: a show or hide item with an effect of its own`).toMatch(/\{el,\s+paragraph\?,\s+effect\?,\s+dir\?,\s+duration\?\}/)
        }
    })

    it("the reference and 'pptc help anim' list exactly the keys of defaults.send and defaults.dim", () => {
        const shape = ExplainDefaultsSchema.shape
        const send = keysOf(shape.send).sort()
        const dim = keysOf(shape.dim).sort()
        expect(send).toEqual([ "color", "hide", "ripple", "show" ])
        const reference = docs["explainer-animations.md"]
        expect(words(/`send` `\{([^`]*)\}`/.exec(reference)?.[1] ?? "").sort()).toEqual(send)
        expect(words(/`dim` `\{([^`]*)\}`/.exec(reference)?.[1] ?? "").sort()).toEqual(dim)
        const help = helpFor([ "anim" ]) ?? ""
        const sendHelp = /"send": \{ ("show"\|"hide"): \{ effect, dir, duration \}, ("ripple"):\s+\{ (color) \} \}/.exec(help)
        expect(sendHelp?.slice(1).flatMap(words).sort()).toEqual(send)
        expect(words(/"dim": \{ ([^}]*) \}/.exec(help)?.[1] ?? "").sort()).toEqual(dim)
    })
})
