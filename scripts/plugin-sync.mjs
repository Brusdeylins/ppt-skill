/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  plugin-sync.mjs: copy the built bundle dst/pptc.mjs into the ppt skill
**  (plugin/skills/ppt/scripts/pptc.mjs), then propagate the version into the
**  skill VERSION sidecars (sync-versions.mjs). Run by `npm run plugin:sync`
**  after the build; plain node fs, so it runs on Windows, macOS and Linux
**  alike (no `cp` in the npm script).
*/

import { readFileSync, writeFileSync } from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..")


/*  write over the existing file, so its mode (executable in git) is kept  */
writeFileSync(path.join(root, "plugin", "skills", "ppt", "scripts", "pptc.mjs"),
    readFileSync(path.join(root, "dst", "pptc.mjs")))
console.log("copied dst/pptc.mjs -> plugin/skills/ppt/scripts/pptc.mjs")

await import("./sync-versions.mjs")
