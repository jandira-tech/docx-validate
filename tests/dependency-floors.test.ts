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
const PNPM_FLOOR = "12.10.0";
const FLOORS: ReadonlyArray<{ name: string; floor: string; advisory: string }> = [
    { name: "vite", floor: "8.3.7", advisory: "GHSA-p4f5-76q4-ffq7" },
    { name: "semver", floor: "7.8.6", advisory: "GHSA-rfgr-cjwv-66j6" },
    { name: "vite-plus", floor: "1.12.0", advisory: "GHSA-wjh6-3hx9-jchm" },
    { name: "pnpm", floor: PNPM_FLOOR, advisory: "GHSA-jg5c-8mvg-5wph" },
];

const root = new URL("../", import.meta.url);
const lockfile = readFileSync(new URL("pnpm-lock.yaml", root), "utf8");
const manifest = JSON.parse(readFileSync(new URL("package.json", root), "utf8")) as {
    packageManager?: string;
};

// SemVer 2.0.0 precedence (§11): the core numerically, then a prerelease
// below its stable release, prerelease identifiers compared one by one
// (numeric ones numerically and below alphanumeric ones). Build metadata
// after `+` is ignored.
function compareVersions(a: string, b: string): number {
    const split = (v: string): [number[], string[]] => {
        const [core = "", pre] = v.split("+", 1)[0]!.split(/-(.*)/s);
        return [core.split(".").map(Number), pre === undefined ? [] : pre.split(".")];
    };
    const [ca, pa] = split(a);
    const [cb, pb] = split(b);
    for (let i = 0; i < 3; i++) {
        const d = (ca[i] ?? 0) - (cb[i] ?? 0);
        if (d !== 0) return d;
    }
    if (pa.length === 0 || pb.length === 0) return pb.length - pa.length;
    for (let i = 0; i < Math.min(pa.length, pb.length); i++) {
        const x = pa[i]!;
        const y = pb[i]!;
        const nx = /^\d+$/.test(x);
        const ny = /^\d+$/.test(y);
        if (nx && ny) {
            const d = Number(x) - Number(y);
            if (d !== 0) return d;
        } else if (nx !== ny) {
            return nx ? -1 : 1;
        } else if (x !== y) {
            return x < y ? -1 : 1;
        }
    }
    return pa.length - pb.length;
}

// Versions of `name` the lockfile's `packages:` section resolves: the
// two-space-indented `name@<version>:` keys (quoted when the name is scoped),
// prerelease and build identifiers included, peer suffixes in `(...)` not.
function lockedVersions(name: string): string[] {
    const escaped = name.replace(/[.*+?^${}()|[\]\\/]/g, "\\$&");
    const key = new RegExp(`^ {2}'?${escaped}@(\\d+\\.\\d+\\.\\d+[0-9A-Za-z.+-]*)(?:\\([^']*\\))*'?:$`, "gm");
    return [...lockfile.matchAll(key)].map((m) => m[1] as string);
}

describe("compareVersions", () => {
    it.each([
        ["8.3.7", "8.3.7", 0],
        ["8.3.8", "8.3.7", 1],
        ["8.3.6", "8.3.7", -1],
        ["8.3.7-beta.1", "8.3.7", -1],
        ["8.3.7", "8.3.7-rc.1", 1],
        ["8.3.7-beta.2", "8.3.7-beta.10", -1],
        ["8.3.7-alpha", "8.3.7-alpha.1", -1],
        ["8.3.7-1", "8.3.7-alpha", -1],
        ["8.3.7+build.5", "8.3.7", 0],
        ["8.4.5000", "8.3.7", 1],
    ])("orders %s against %s as %i", (a, b, sign) => {
        expect(Math.sign(compareVersions(a, b))).toBe(sign);
    });
});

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
        const match = /^pnpm@(\d+\.\d+\.\d+[0-9A-Za-z.+-]*)$/.exec(manifest.packageManager ?? "");
        expect(match, `packageManager is ${manifest.packageManager}`).not.toBeNull();
        expect(compareVersions(match?.[1] as string, PNPM_FLOOR)).toBeGreaterThanOrEqual(0);
    });
});
