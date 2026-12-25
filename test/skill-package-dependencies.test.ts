import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, readFileSync } from "node:fs";
// @ts-expect-error - plain .mjs tool, no types.
import { skillPackageJson } from "../scripts/build-skill.mjs";

/**
 * The packaged skill's package.json has to name every package a shipped file
 * imports. `lib/ssf-charts.js` imports `jszip` (dynamically, and external in
 * vite.config.lib.ts) while the manifest listed only pptxgenjs: npm hoists jszip
 * because pptxgenjs depends on it, so the gap hid, and a strict installer such
 * as pnpm links only what a manifest names.
 *
 * Reads the sources and the built library in place rather than the zip under
 * skill-dist, which test/skill.test.ts deletes and rebuilds while this file runs.
 */
const BARE_IMPORT = /(?:from|import\s*\()\s*["']([^."'/][^"']*)["']/g;
const SHIPPED = [
  "skill/scripts/render-pptx.mjs",
  "skill/scripts/pptx-paint.mjs",
  "scripts/render-batch.mjs", // shipped as scripts/render-svg.mjs
  "dist-lib/ssf-charts.js", // shipped as lib/ssf-charts.js
];

const packageOf = (spec: string) => (spec.startsWith("@") ? spec.split("/").slice(0, 2).join("/") : spec.split("/")[0]);

describe("packaged skill package.json", () => {
  beforeAll(() => {
    if (existsSync("dist-lib/ssf-charts.js")) return;
    const r = spawnSync(
      process.execPath,
      ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"],
      {
        encoding: "utf8",
      },
    );
    if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
  }, 180_000);

  const manifest = skillPackageJson();
  const declared = new Set([...Object.keys(manifest.dependencies), ...Object.keys(manifest.optionalDependencies)]);

  it("declares every bare import the shipped files make", () => {
    const missing = new Set<string>();
    for (const file of SHIPPED) {
      for (const m of readFileSync(file, "utf8").matchAll(BARE_IMPORT)) {
        const name = packageOf(m[1]);
        if (!name.startsWith("node:") && !/\s/.test(name) && !declared.has(name)) missing.add(`${file} -> ${name}`);
      }
    }
    expect([...missing]).toEqual([]);
  });

  it("pins jszip and pptxgenjs to the ranges the repo itself uses", () => {
    const repo = JSON.parse(readFileSync("package.json", "utf8")).dependencies;
    expect(manifest.dependencies).toEqual({ jszip: repo.jszip, pptxgenjs: repo.pptxgenjs });
  });

  it("is what SKILL.md tells the user to install", () => {
    // The zip ships this package.json beside SKILL.md, so the setup step is a bare `npm install`
    // that reads it. Naming the packages instead (`npm install pptxgenjs jszip`) ignores the ranges.
    const line = readFileSync("skill/SKILL.md", "utf8")
      .split("\n")
      .find((l) => /One-time setup/.test(l));
    expect(line).toMatch(/run `npm install` in this skill's folder/);
    expect(line, "SKILL.md names packages to install, which skips the ranges in package.json").not.toMatch(
      /npm install\s+[@\w]/,
    );
    expect(Object.keys(manifest.dependencies).length).toBeGreaterThan(0);
  });

  it("carries the repository's license and ships the LICENSE file", () => {
    const root = JSON.parse(readFileSync("package.json", "utf8")).license;
    expect(root).toBeTruthy();
    expect(manifest.license).toBe(root);
    expect(readFileSync("scripts/build-skill.mjs", "utf8")).toContain('cpSync("LICENSE"');
  });
});
