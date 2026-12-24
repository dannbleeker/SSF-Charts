import { describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readdirSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * The build targets the oldest browsers the pane must run on.
 *
 * Vite's default target (Safari 16.4, Chrome 111) lets the CSS minifier rewrite `@media (max-width: 260px)` as
 * `@media (width<=260px)`. Chrome 100 to 103 and Safari 15 to 16.3 do not read that range syntax and drop the rule, so the
 * narrow-pane layout is lost there without any error. This builds the pane for real and reads the CSS it wrote.
 */
describe("the built CSS", () => {
  it("keeps the narrow-pane rules in the form old browsers read", () => {
    const out = mkdtempSync(join(tmpdir(), "build-target-"));
    const r = spawnSync(
      process.execPath,
      ["node_modules/vite/bin/vite.js", "build", "--outDir", out, "--emptyOutDir"],
      {
        encoding: "utf8",
      },
    );
    expect(r.status, r.stderr).toBe(0);
    const css = readdirSync(join(out, "assets"))
      .filter((f) => f.endsWith(".css"))
      .map((f) => readFileSync(join(out, "assets", f), "utf8"))
      .join("\n");
    expect(css).toMatch(/@media\s*\(max-width:\s*260px\)/);
    expect(css).not.toMatch(/@media[^{]*\(width\s*[<>]=?/);
  }, 120000);

  it("is set for both configs, so the library the pane bundles is lowered the same way", () => {
    for (const f of ["vite.config.ts", "vite.config.lib.ts"]) {
      const src = readFileSync(f, "utf8");
      expect(src, f).toMatch(/chrome100/);
      expect(src, f).toMatch(/safari15/);
    }
  });
});
