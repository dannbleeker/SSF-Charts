import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";

/**
 * The two shipped renderers say what is wrong with a file instead of exiting 0 over nothing.
 *
 * render-pptx.mjs wrote a blank, untagged slide for a chart with no values (an all-zero untitled pie, an empty
 * funnel) and exited 0; render-batch.mjs (shipped as render-svg.mjs) wrote nothing for `[]` and exited 0, and gave no
 * hint for a `{"charts": [...]}` wrapper, which render-pptx.mjs already names.
 */

const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB)) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180_000);

const dir = mkdtempSync(join(tmpdir(), "pc-guards-"));
const write = (name: string, value: unknown) => {
  const file = join(dir, name);
  writeFileSync(file, JSON.stringify(value));
  return file;
};
const run = (args: string[]) => spawnSync(process.execPath, args, { encoding: "utf8" });

const good = { kind: "pie", data: { categories: ["A", "B"], series: [{ name: "S", values: [3, 1] }] } };

describe("render-pptx.mjs on a chart that draws nothing", () => {
  it.each([
    [
      "an all-zero untitled pie",
      { kind: "pie", data: { categories: ["A", "B"], series: [{ name: "S", values: [0, 0] }] } },
    ],
    ["an empty funnel", { kind: "funnel", data: { categories: [], series: [] } }],
    [
      "a TITLED all-zero pie",
      { kind: "pie", title: "Share", data: { categories: ["A", "B"], series: [{ name: "S", values: [0, 0] }] } },
    ],
    ["a TITLED empty funnel", { kind: "funnel", title: "Funnel", data: { categories: [], series: [] } }],
    [
      "a TITLED treemap of negatives",
      { kind: "treemap", title: "Sizes", data: { categories: ["A", "B"], series: [{ name: "S", values: [-3, -1] }] } },
    ],
  ])("%s becomes an error slide naming it, and the run exits 1", async (_name, empty) => {
    const out = join(dir, "out.pptx");
    const r = run(["skill/scripts/render-pptx.mjs", write("c.json", [empty, good]), out]);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("chart 1: nothing was drawn");
    expect(r.stdout).toContain("1 failed");
    const zip = await JSZip.loadAsync(readFileSync(out));
    expect(await zip.file("ppt/slides/slide1.xml")!.async("string")).toContain("Chart 1 failed: nothing was drawn");
    expect(await zip.file("ppt/slides/slide2.xml")!.async("string")).not.toContain("failed");
  });
});

describe("render-pptx.mjs on a scatter whose rows are not named X and Y", () => {
  const table = (names: [string, string]) => ({
    kind: "scatter",
    title: "Pasted",
    data: {
      categories: ["A", "B", "C"],
      series: [
        { name: names[0], values: [1, 2, 3] },
        { name: names[1], values: [3, 2, 5] },
      ],
    },
  });
  it("says why nothing was drawn", () => {
    const r = run([
      "skill/scripts/render-pptx.mjs",
      write("xy.json", [table(["Price", "Margin"])]),
      join(dir, "xy.pptx"),
    ]);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("nothing was drawn — a scatter or bubble chart needs rows named X and Y");
  });
  it("draws with rows named X and Y", () => {
    const r = run(["skill/scripts/render-pptx.mjs", write("xy2.json", [table(["X", "Y"])]), join(dir, "xy2.pptx")]);
    expect(r.status).toBe(0);
  });
});

describe("render-pptx.mjs on sparse charts that do draw something", () => {
  it.each([
    [
      "one zero bar",
      { kind: "waterfall", title: "T", data: { categories: ["A"], series: [{ name: "S", values: [0] }] } },
    ],
    [
      "a line of one point",
      { kind: "line", title: "T", data: { categories: ["A"], series: [{ name: "S", values: [4] }] } },
    ],
    ["an agenda", { kind: "agenda", chapters: ["One", "Two"], highlight: 0 }],
  ])("%s is written, exit 0", (_name, cfg) => {
    const r = run(["skill/scripts/render-pptx.mjs", write("s.json", [cfg]), join(dir, "sparse.pptx")]);
    expect(r.stderr).not.toContain("nothing was drawn");
    expect(r.status).toBe(0);
  });
});

describe("render-batch.mjs input guards", () => {
  it("an empty array is refused, not a silent success", () => {
    const r = run(["scripts/render-batch.mjs", write("empty.json", []), join(dir, "o1")]);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("no chart configs in that file");
  });

  for (const script of ["scripts/render-batch.mjs", "skill/scripts/render-pptx.mjs"])
    it(`${script}: a long key of a wrapper object is cut, not printed whole`, () => {
      const r = run([script, write("longkey.json", { ["k".repeat(3000)]: [good] }), join(dir, "o3.pptx")]);
      expect(r.status).toBe(1);
      expect(r.stderr).toContain(`did you mean the "${"k".repeat(40)}…" array`);
    });

  for (const script of ["scripts/render-batch.mjs", "skill/scripts/render-pptx.mjs"])
    it(`${script}: a name that is shown whole gets no mark of a cut, whatever it is written in`, () => {
      const r = run([script, write("emojikind.json", { kind: "😀".repeat(25), data: {} }), join(dir, "o5.pptx")]);
      expect(r.status).toBe(1);
      expect(r.stderr).toContain("😀".repeat(25));
      expect(r.stderr).not.toContain("…");
    });

  it("a wrapper object names the array inside it", () => {
    const r = run(["scripts/render-batch.mjs", write("wrapped.json", { charts: [good] }), join(dir, "o2")]);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain('did you mean the "charts" array');
  });

  it("a primitive is named", () => {
    const r = run(["scripts/render-batch.mjs", write("num.json", 5), join(dir, "o3")]);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("got a number");
  });

  it("a good file still renders", () => {
    const r = run(["scripts/render-batch.mjs", write("ok.json", [good]), join(dir, "o4")]);
    expect(r.status).toBe(0);
  });
});

describe("the deck's document properties", () => {
  it("name SSF Charts, not the writer library", async () => {
    const out = join(dir, "props.pptx");
    const r = run(["skill/scripts/render-pptx.mjs", write("p.json", [good]), out]);
    expect(r.status).toBe(0);
    const zip = await JSZip.loadAsync(readFileSync(out));
    const core = await zip.file("docProps/core.xml")!.async("string");
    const app = await zip.file("docProps/app.xml")!.async("string");
    expect(core).toContain("<dc:title>SSF Charts</dc:title>");
    expect(core).toContain("<dc:creator>SSF Charts</dc:creator>");
    expect(app).toContain("<Company>SSF Charts</Company>");
    expect(core + app).not.toContain("PptxGenJS");
  });
});

describe("the add-in's generated deck carries the same document properties", () => {
  it("names SSF Charts too", async () => {
    const { buildChart } = await import("../src/core/chart");
    const { buildDeckBase64 } = await import("../src/render/pptx-deck");
    const { base64 } = await buildDeckBase64([{ scene: buildChart(good as never) }]);
    const zip = await JSZip.loadAsync(base64, { base64: true });
    const core = await zip.file("docProps/core.xml")!.async("string");
    expect(core).toContain("<dc:title>SSF Charts</dc:title>");
    expect(core).not.toContain("PptxGenJS");
  });
});
