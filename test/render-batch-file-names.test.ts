import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readdirSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * render-batch.mjs (shipped as render-svg.mjs) names a preview after the chart's
 * title. A long title must not make the name too long for the file system, and a
 * write that fails must name the file and say why.
 */
const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB)) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180000);

const pie = (title: string) => ({
  kind: "pie",
  title,
  data: { categories: ["a", "b"], series: [{ name: "s", values: [1, 2] }] },
});
const render = (dir: string, cfgs: unknown[], out: string) => {
  writeFileSync(join(dir, "c.json"), JSON.stringify(cfgs));
  return spawnSync(process.execPath, ["scripts/render-batch.mjs", join(dir, "c.json"), out], { encoding: "utf8" });
};

describe("render-batch file names", () => {
  it("a title keeps the marks its letters carry, and a long one is not cut through a letter", () => {
    const dir = mkdtempSync(join(tmpdir(), "rb-names-"));
    render(dir, [pie("\u0e2a\u0e27\u0e31\u0e2a\u0e14\u0e35"), pie("a".repeat(59) + "\u{20000}b")], join(dir, "out"));
    expect(readdirSync(join(dir, "out")).sort()).toEqual([
      "01-\u0e2a\u0e27\u0e31\u0e2a\u0e14\u0e35.svg",
      `02-${"a".repeat(59)}\u{20000}.svg`,
    ]);
  });

  it("a title with no letter or digit falls back to the kind", () => {
    const dir = mkdtempSync(join(tmpdir(), "rb-names-"));
    render(dir, [pie(""), pie("???")], join(dir, "out"));
    expect(readdirSync(join(dir, "out")).sort()).toEqual(["01-pie.svg", "02-pie.svg"]);
  });

  it("a title of false is no title, so the name is the kind", () => {
    const dir = mkdtempSync(join(tmpdir(), "rb-names-"));
    render(dir, [{ ...pie(""), title: false } as never], join(dir, "out"));
    expect(readdirSync(join(dir, "out"))).toEqual(["01-pie.svg"]);
  });

  it("a very long title still gets its preview, under a short name", () => {
    const dir = mkdtempSync(join(tmpdir(), "rb-names-"));
    const title = "Quarterly revenue growth by region and product line, with the new pricing model. ".repeat(4);
    const r = render(dir, [pie(title)], join(dir, "out"));
    expect(r.stderr).toBe("");
    expect(r.status).toBe(0);
    const files = readdirSync(join(dir, "out"));
    expect(files).toHaveLength(1);
    expect(files[0].length).toBeLessThanOrEqual(80);
    expect(files[0]).toMatch(/^01-quarterly-revenue-growth/);
  });

  it("two titles that share a long prefix stay two files", () => {
    const dir = mkdtempSync(join(tmpdir(), "rb-names-"));
    const stem = "x".repeat(100);
    const r = render(dir, [pie(`${stem} one`), pie(`${stem} two`)], join(dir, "out"));
    expect(r.status).toBe(0);
    expect(readdirSync(join(dir, "out"))).toHaveLength(2);
  });

  it("a write that fails names the file and the reason", () => {
    const dir = mkdtempSync(join(tmpdir(), "rb-names-"));
    const out = join(dir, "out");
    mkdirSync(join(out, "01-share.svg"), { recursive: true }); // a folder where the file must go
    const r = render(dir, [pie("Share")], out);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("chart 1: could not write");
    expect(r.stderr).toContain("01-share.svg");
    expect(r.stderr).toMatch(/EISDIR|EPERM|EACCES/);
  });
});
