/*
 * Copyright 2026 Jandira Technologies, LLC
 * Licensed under the Apache License, Version 2.0.
 */

/**
 * `pnpm run cspell` is the repository spell check. These names are real
 * identifiers in tracked files, not typos: MS-ODRAWXML and Microsoft's
 * internal schema filenames in `src/scripts/office/schemas/SOURCES.md`, and
 * the Gitar review bot named in `tests/element-fixture-scripts.test.ts`.
 */

import { execFileSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

import { describe, expect, it } from "vitest";

const root = path.join(path.dirname(fileURLToPath(import.meta.url)), "..");

describe("cspell dictionary", () => {
    it("accepts documented schema filenames and the Gitar review-bot name", () => {
        expect(() =>
            execFileSync(
                "pnpm",
                ["exec", "cspell", "--no-progress", "src/scripts/office/schemas/SOURCES.md", "tests/element-fixture-scripts.test.ts"],
                { cwd: root, encoding: "utf8" },
            ),
        ).not.toThrow();
    });
});
