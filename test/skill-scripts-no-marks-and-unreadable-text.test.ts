import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { buildChart } from "../src/core/chart";
import { sceneToSvg } from "../src/render/svg";
import type { ChartConfig } from "../src/core/types";

/**
 * Both shipped renderers (render-pptx.mjs, and render-batch.mjs which ships as render-svg.mjs):
 * - a chart that draws no mark is refused by both, with the same reason and a non-zero exit (render-batch wrote an empty
 *   frame and exited 0);
 * - a title, category or series name that is an object is drawn blank and SAID, not drawn as "[object Object]".
 */

const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB) && readFileSync(LIB, "utf8").includes("drawsNoMarks")) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180_000);

const dir = mkdtempSync(join(tmpdir(), "pc-nomarks-"));
const write = (name: string, value: unknown) => {
  const file = join(dir, name);
  writeFileSync(file, JSON.stringify(value));
  return file;
};
const run = (args: string[]) => spawnSync(process.execPath, args, { encoding: "utf8", cwd: process.cwd() });
const SCRIPTS = [
  ["render-pptx.mjs", "skill/scripts/render-pptx.mjs", (n: string) => join(dir, `${n}.pptx`)],
  ["render-batch.mjs", "scripts/render-batch.mjs", (n: string) => join(dir, `${n}-svg`)],
] as const;
const data = { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] };

describe.each(SCRIPTS)("%s", (_name, script, out) => {
  it("refuses a chart that draws no mark, with the reason, and exits 1", () => {
    const pie = {
      kind: "pie",
      title: "Empty",
      data: { categories: ["A", "B"], series: [{ name: "S", values: [0, 0] }] },
    };
    const r = run([script, write("pie.json", pie), out("pie")]);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("chart 1: nothing was drawn — the chart has no values to draw");
  });

  it("refuses a scatter with no X and Y rows by name", () => {
    const r = run([script, write("sc.json", { kind: "scatter", data }), out("sc")]);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("nothing was drawn — a scatter or bubble chart needs rows named X and Y");
  });

  it("refuses a candlestick with no price rows by name", () => {
    const r = run([script, write("cs.json", { kind: "candlestick", data }), out("cs")]);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("nothing was drawn — a candlestick chart needs rows named Open, High, Low and Close");
  });

  it("says which values lie past the last category", () => {
    const long = { categories: ["A", "B"], series: [{ name: "Nord", values: [1, 2, 3, 4] }] };
    const r = run([script, write("lv.json", { kind: "clustered", data: long }), out("lv")]);
    expect(r.status).toBe(0);
    expect(r.stderr).toMatch(/Nord.*4 values.*2 categories/);
  });

  it("says which text could not be read, once for the chart, and does not refuse it", () => {
    const cfg = {
      kind: "clustered",
      title: { text: "Revenue" },
      data: { categories: [{ a: 1 }, "B"], series: [{ name: { n: 1 }, values: [1, 2] }] },
    };
    const r = run([script, write("obj.json", cfg), out("obj")]);
    expect(r.status).toBe(0);
    expect(r.stderr.match(/chart 1: note: /g)).toHaveLength(1);
    expect(r.stderr).toContain("the title, 1 category name, 1 series name could not be read as text");
    expect(r.stderr).toContain("are drawn blank");
  });

  it("says is for one thing and are for several", () => {
    const one = run([script, write("one.json", { kind: "clustered", title: { t: 1 }, data }), out("one")]);
    expect(one.stderr).toContain("the title could not be read as text");
    expect(one.stderr).toMatch(/and is drawn blank/);
    const two = { kind: "clustered", data: { categories: [{ a: 1 }, { b: 2 }], series: data.series } };
    const r = run([script, write("two.json", two), out("two")]);
    expect(r.stderr).toContain("2 category names could not be read as text");
    expect(r.stderr).toMatch(/and are drawn blank/);
  });

  it("says nothing about text that is text", () => {
    const r = run([script, write("fine.json", { kind: "clustered", title: 2024, data }), out("fine")]);
    expect(r.status).toBe(0);
    expect(r.stderr).not.toContain("could not be read as text");
  });
});

describe("the engine draws a text field that is an object blank", () => {
  it("shows no [object Object] for a title, a category or a series name", () => {
    const cfg = {
      kind: "clustered",
      title: { text: "Revenue" },
      footnote: ["x"],
      valueAxisTitle: { y: 1 },
      data: { categories: [{ a: 1 }, [], "C"], series: [{ name: { n: 1 }, values: [1, 2, 3] }] },
    } as unknown as ChartConfig;
    expect(sceneToSvg(buildChart(cfg), {})).not.toContain("[object Object]");
  });
});
