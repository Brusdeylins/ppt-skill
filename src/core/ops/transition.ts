/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/ops/transition: a slide's transition as the ops give it
**  (slide.add/slide.fill `transition`, slide.morph) checked against the
**  transition catalogue -- an unknown transition or option names the
**  valid ones -- and planned for the engine.
*/

import { PptcError } from "../../infra/errors.js"
import type { Transition } from "../../schema/payloads.js"
import { findTransition } from "../anim/transitions.js"
import type { PlannedTransition } from "./registry.js"

/**
 *  Plan a transition field.
 *
 *  @param t - the transition as given (`"none"` removes it)
 *  @returns the planned transition
 *  @throws PptcError E_SCHEMA for an unknown transition or option, `by`
 *          on another transition than Morph, `dir` on Morph, a duration
 *          on no effect
 */
export const planTransition = (t: Transition): PlannedTransition => {
    if (t === "none")
        return { kind: "none" }
    if (t.type === "morph" && t.dir !== undefined)
        throw new PptcError("E_SCHEMA", "transition 'morph' takes 'by' (object, word, char), not 'dir'")
    if (t.type !== "morph" && t.by !== undefined)
        throw new PptcError("E_SCHEMA", `transition '${t.type}' takes no 'by' (only 'morph' does)`)
    const ref = findTransition(t.type, t.type === "morph" ? t.by ?? "object" : t.dir)
    if (typeof ref === "string")
        throw new PptcError("E_SCHEMA", ref)
    if (t.type === "none" && t.duration !== undefined)
        throw new PptcError("E_SCHEMA", "transition 'none' has no duration (it shows the slide at once)")
    const click = t.advance?.click ?? true
    const after = t.advance?.after ?? null
    if (t.type === "none" && click && after === null)
        return { kind: "none" }
    return { kind: "set", type: t.type, dir: ref.dir, duration: t.duration ?? null, click, after }
}
