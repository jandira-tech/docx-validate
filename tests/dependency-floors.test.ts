/*
 * Copyright 2026 Jandira Technologies, LLC
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *     http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";

// Each floor is the first release that fixes an advisory the lockfile or the
// `packageManager` pin once resolved below it (#1285). A dependency refresh
// that moves any of them back under its floor reopens that advisory.
const FLOORS: ReadonlyArray<{ name: string; floor: string; advisory: string }> = [
    { name: "vite", floor: "8.3.7", advisory: "GHSA-p4f5-76q4-ffq7" },
    { name: "semver", floor: "7.8.6", advisory: "GHSA-rfgr-cjwv-66j6" },
    { name: "vite-plus", floor: "1.12.0", advisory: "GHSA-wjh6-3hx9-jchm" },
    { name: "pnpm", floor: "12.10.0", advisory: "GHSA-jg5c-8mvg-5wph" },
];

const root = new URL("../", import.meta.url);
const lockfile = readFileSync(new URL("pnpm-lock.yaml", root), "utf8");
const manifest = JSON.parse(readFileSync(new URL("package.json", root), "utf8")) as {
    packageManager?: string;
};

function compareVersions(a: string, b: string): number {
    const pa = a.split(".").map(Number);
    const pb = b.split(".").map(Number);
    for (let i = 0; i < 3; i++) {
        const d = (pa[i] ?? 0) - (pb[i] ?? 0);
        if (d !== 0) return d;
    }
    return 0;
}

// Versions of `name` the lockfile's `packages:` section resolves: the
// two-space-indented `name@x.y.z:` keys (quoted when the name is scoped).
function lockedVersions(name: string): string[] {
    const escaped = name.replace(/[.*+?^${}()|[\]\\/]/g, "\\$&");
    const key = new RegExp(`^ {2}'?${escaped}@(\\d+\\.\\d+\\.\\d+)[^:']*'?:$`, "gm");
    return [...lockfile.matchAll(key)].map((m) => m[1] as string);
}

describe("dependency floors", () => {
    for (const { name, floor, advisory } of FLOORS) {
        it(`resolves ${name} at or above ${floor} (${advisory})`, () => {
            const versions = lockedVersions(name);
            expect(versions.length, `${name} is not in pnpm-lock.yaml`).toBeGreaterThan(0);
            for (const v of versions) {
                expect(compareVersions(v, floor), `${name}@${v} is below ${floor}`).toBeGreaterThanOrEqual(0);
            }
        });
    }

    it("pins packageManager to a patched pnpm", () => {
        const match = /^pnpm@(\d+\.\d+\.\d+)$/.exec(manifest.packageManager ?? "");
        expect(match, `packageManager is ${manifest.packageManager}`).not.toBeNull();
        expect(compareVersions(match?.[1] as string, "12.10.0")).toBeGreaterThanOrEqual(0);
    });
});
