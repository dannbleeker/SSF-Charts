import { describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { copyFileSync, mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * The first thing a new user of the packaged skill does is run a script in a
 * folder nobody has run `npm install` in. `render-pptx.mjs` imported pptxgenjs
 * statically, so Node died with an ERR_MODULE_NOT_FOUND stack that names a path
 * and says nothing about the fix. The script now names the package and the
 * command, as its other failures do.
 *
 * Only the two scripts are copied, into a folder with no node_modules anywhere
 * above it: nothing here needs the engine, because the dependency check is the
 * first thing the script does.
 */
describe("render-pptx.mjs without `npm install`", () => {
  it("says which package is missing and how to install it, without a Node stack", () => {
    const dir = mkdtempSync(join(tmpdir(), "ssf-skill-nodeps-"));
    for (const f of ["render-pptx.mjs", "pptx-paint.mjs"]) copyFileSync(join("skill", "scripts", f), join(dir, f));
    const input = join(dir, "charts.json");
    writeFileSync(input, "[]");
    const r = spawnSync(process.execPath, [join(dir, "render-pptx.mjs"), input, join(dir, "o.pptx")], {
      encoding: "utf8",
      cwd: dir,
    });
    expect(r.status).not.toBe(0);
    expect(r.stderr).toMatch(/pptxgenjs/);
    expect(r.stderr).toMatch(/npm install/);
    expect(r.stderr).not.toMatch(/\n\s+at .*\(.*:\d+:\d+\)|node:internal|Node\.js v\d+|ERR_MODULE_NOT_FOUND/);
    expect(r.stderr.trim().split("\n")).toHaveLength(1);
  });
});
