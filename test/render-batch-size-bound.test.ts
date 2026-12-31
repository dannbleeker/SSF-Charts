import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * render-batch.mjs (shipped as render-svg.mjs) had no size bound: a 4,096 x 256 stacked chart took 10 s and wrote a
 * 131 MB preview, where render-pptx.mjs refuses a chart that size at once. A chart past the preview's line is refused
 * on its own, naming it, and the other charts in the file are still drawn.
 */
const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB)) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180000);

const grid = (kind: string, cats: number, series: number) => ({
  kind,
  title: `${cats} x ${series}`,
  data: {
    categories: Array.from({ length: cats }, (_, i) => `c${i}`),
    series: Array.from({ length: series }, (_, s) => ({
      name: `s${s}`,
      values: Array.from({ length: cats }, (_, i) => (i % 7) + s + 1),
    })),
  },
});

describe("render-batch refuses a chart too big for an SVG preview", () => {
  it("names the chart and writes nothing for it, without building it", () => {
    const dir = mkdtempSync(join(tmpdir(), "rb-size-"));
    writeFileSync(join(dir, "c.json"), JSON.stringify([grid("stacked", 20, 3), grid("stacked", 4096, 256)]));
    const t0 = Date.now();
    const r = spawnSync(process.execPath, ["scripts/render-batch.mjs", join(dir, "c.json"), join(dir, "out")], {
      encoding: "utf8",
    });
    expect(r.stderr).toMatch(/chart 2: this one chart is too big for an SVG preview \(chart 2 of 2;/);
    expect(r.stderr).toContain("50,000");
    expect(r.status).toBe(1);
    // The small chart is drawn; the big one has no file.
    expect(readdirSync(join(dir, "out"))).toHaveLength(1);
    expect(Date.now() - t0).toBeLessThan(5000);
  }, 20000);
});

describe("render-batch draws a chart larger than a slide at the size the deck does", () => {
  it("fits it and says so", () => {
    const dir = mkdtempSync(join(tmpdir(), "rb-fit-"));
    const big = { ...grid("stacked", 3, 2), width: 2000, height: 1000 };
    writeFileSync(join(dir, "c.json"), JSON.stringify([big]));
    const r = spawnSync(process.execPath, ["scripts/render-batch.mjs", join(dir, "c.json"), join(dir, "out")], {
      encoding: "utf8",
    });
    expect(r.stderr).toContain("larger than the slide, which is 960 x 540 pt, so it is drawn at 960 x 480");
    const [file] = readdirSync(join(dir, "out"));
    expect(readFileSync(join(dir, "out", file), "utf8")).toContain('width="960" height="480"');
  }, 20000);
});
