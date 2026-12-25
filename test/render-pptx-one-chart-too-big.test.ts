import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";
import {
  MAX_CHART_SHAPES,
  MAX_DECK_SHAPES,
  MAX_IMAGE_NODES,
  chartRefusal,
  countXmlNodes,
} from "../skill/scripts/pptx-paint.mjs";

/**
 * ONE CHART THAT IS TOO BIG IS REFUSED, WHEREVER IT SITS IN THE FILE.
 *
 * The deck's line exempted the first chart ("one big chart is the author's to size"), so one chart of 4,096 categories x
 * 256 series (a million shapes) went to the writer and never finished. Measured on the writer, one chart takes 29 s at
 * 32,777 shapes, 90 s at 65,553, 160 s at 69,649 and does not finish at 98,329 (see `MAX_CHART_SHAPES`), and the
 * 4,096 x 40 chart named in docs/WHAT-WE-KNOW.md (327,641 shapes) had not finished at 160 s either. A chart past the line is
 * stopped before it is built where the engine's estimate says so, and at the line where the build is stopped on the way.
 */

const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB)) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180_000);

const dir = mkdtempSync(join(tmpdir(), "pc-one-chart-"));
const write = (name: string, value: unknown) => {
  const file = join(dir, name);
  writeFileSync(file, JSON.stringify(value));
  return file;
};
const grid = (kind: string, categories: number, series: number, extra: object = {}) => ({
  kind,
  ...extra,
  data: {
    categories: Array.from({ length: categories }, (_, i) => `c${i}`),
    series: Array.from({ length: series }, (_, s) => ({
      name: `s${s}`,
      values: Array.from({ length: categories }, (_, i) => 1 + ((i * 7 + s * 3) % 20)),
    })),
  },
});
// A child that has not finished in 60 s is stopped: a writer with no line fails on its exit status and not by hanging the run.
const render = (input: string, out: string) =>
  spawnSync(process.execPath, ["skill/scripts/render-pptx.mjs", input, out], { encoding: "utf8", timeout: 60_000 });

describe("the sentence for one chart that is too big", () => {
  it("says it is this chart, how big the line is, and what helps", () => {
    const why = chartRefusal(0, 1);
    expect(why).toContain("this one chart is too big");
    expect(why).toContain(MAX_CHART_SHAPES.toLocaleString("en-US"));
    expect(why).toContain("fewer categories or fewer series");
    expect(why).toContain('"render": "image"');
    expect(why, "a file of one chart does not number it").not.toMatch(/chart \d+ of/);
  });

  it("names which chart of a longer file, and says the others are not the problem", () => {
    const why = chartRefusal(1, 3);
    expect(why).toContain("chart 2 of 3");
    expect(why).toContain("the other charts in the file are not the problem");
  });

  it("is below the deck's line, since time is what a single chart runs out of first", () => {
    expect(MAX_CHART_SHAPES).toBeLessThan(MAX_DECK_SHAPES);
    // The largest charts measured to finish (65,553 stacked, 65,529 area shapes) are under it, the next one measured (69,649) is not.
    expect(MAX_CHART_SHAPES).toBeGreaterThan(65_553);
    expect(MAX_CHART_SHAPES).toBeLessThan(69_649);
  });
});

describe("the writer refuses one chart past the line", () => {
  it("4,096 x 40 area (327,641 shapes, the chart the notes called drawable) is refused at once with the message and an error slide", () => {
    const out = join(dir, "a.pptx");
    const t = Date.now();
    const r = render(write("a.json", grid("area", 4096, 40)), out);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("chart 1: this one chart is too big");
    expect(r.stderr).not.toMatch(/chart 1 of/);
    expect(r.stderr).not.toMatch(/heap out of memory/);
    expect(Date.now() - t, "refused, not built and written").toBeLessThan(30_000);
    expect(r.stdout).toContain("1 failed");
  }, 90_000);

  it("4,096 x 256 stacked (a million shapes) is refused at once", () => {
    const t = Date.now();
    const r = render(write("b.json", grid("stacked", 4096, 256)), join(dir, "b.pptx"));
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("this one chart is too big");
    expect(Date.now() - t).toBeLessThan(30_000);
  }, 90_000);

  it("a chart the estimate lets through is stopped at the line while it is being built (4,096 x 17 stacked, 69,649 shapes)", () => {
    // 4,096 x 17 is under the estimate's refusal (it says about 51,000 where 69,649 are drawn), so it is the BUILD that
    // stops it. Unstopped it is a 160 s write.
    const t = Date.now();
    const r = render(write("c.json", grid("stacked", 4096, 17)), join(dir, "c.pptx"));
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("this one chart is too big");
    expect(Date.now() - t).toBeLessThan(30_000);
  }, 90_000);

  it("names the chart and leaves the others of the file drawn", async () => {
    const small = (k: number) => grid("clustered", 12, 3, { title: `Small ${k}` });
    const out = join(dir, "d.pptx");
    const r = render(write("d.json", [small(1), grid("area", 4096, 40), small(3)]), out);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("chart 2: this one chart is too big");
    expect(r.stderr).toContain("chart 2 of 3");
    const zip = await JSZip.loadAsync(readFileSync(out));
    expect(Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))).toHaveLength(3);
    // Two charts carry their settings; the refused one is an error slide and carries none.
    expect(Object.keys(zip.files).filter((f) => /^ppt\/tags\/tag\d+\.xml$/.test(f))).toHaveLength(2);
  }, 90_000);
});

describe("what works still works", () => {
  it("the same 4,096 x 40 chart as ONE PICTURE (render: image) is drawn", () => {
    const out = join(dir, "e.pptx");
    const r = render(write("e.json", grid("area", 4096, 40, { render: "image" })), out);
    expect(r.status, r.stderr).toBe(0);
    expect(r.stdout).toContain("1 as a picture");
  }, 90_000);

  it("an ordinary chart is drawn, at the size its estimate comes nowhere near", () => {
    const out = join(dir, "f.pptx");
    const r = render(write("f.json", grid("stacked", 512, 8)), out);
    expect(r.status, r.stderr).toBe(0);
    expect(r.stdout).toContain("1 slide, all as native shapes");
  }, 90_000);
});

describe("an image-mode chart past the rasteriser's node limit", () => {
  it("is refused in the chart sentence, not left to the library's own text, and the summary does not call it native shapes", async () => {
    const out = join(dir, "g.pptx");
    const small = grid("clustered", 12, 3, { title: "Small" });
    const r = render(write("g.json", [small, grid("stacked", 4096, 256, { render: "image" })]), out);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("chart 2: this one chart is too big to draw as a picture (chart 2 of 2;");
    expect(r.stderr).toContain(MAX_IMAGE_NODES.toLocaleString("en-US"));
    expect(r.stderr).not.toMatch(/nodes limit/);
    // One slide drawn as shapes, one error slide: the failed chart is in no mode's count.
    expect(r.stdout).toContain("2 slides: 1 as native shapes (1 failed");
    const zip = await JSZip.loadAsync(readFileSync(out));
    const slide2 = await zip.file("ppt/slides/slide2.xml")!.async("string");
    expect(slide2).not.toMatch(/nodes limit/);
    expect(slide2).toContain("too big to draw as a picture");
  }, 120_000);

  it("counts XML nodes as elements plus text runs, and not the whitespace between", () => {
    expect(countXmlNodes('<svg a="1">\n<g><text>hi</text><rect/></g>\n</svg>')).toBe(5);
  });
});
