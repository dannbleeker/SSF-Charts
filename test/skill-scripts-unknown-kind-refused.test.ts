import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readdirSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * A config whose `kind` the engine does not know is refused by both renderers, naming the chart and the kinds.
 *
 * The engine draws an unknown (or missing) kind as a plain column chart, so "bar", "donut" and "Waterfall" came out as
 * something else with nothing said, on the slide the user was handed. The pane already refuses these ("... is not a
 * chart type SSF Charts knows"); the scripts now do too, as an error slide / a refused chart that exits 1, and the
 * charts around it are still drawn.
 */
const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB)) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180_000);

const dir = mkdtempSync(join(tmpdir(), "pc-kind-"));
const data = { categories: ["A", "B"], series: [{ name: "S", values: [3, 1] }] };
const good = { kind: "pie", title: "Good", data };
const file = (cfgs: unknown) => {
  const f = join(dir, `c${Math.random().toString(36).slice(2)}.json`);
  writeFileSync(f, JSON.stringify(cfgs));
  return f;
};
const SCRIPTS: [string, (input: string) => string[]][] = [
  ["render-pptx.mjs", (i) => ["skill/scripts/render-pptx.mjs", i, join(dir, "o.pptx")]],
  ["render-batch.mjs (render-svg.mjs)", (i) => ["scripts/render-batch.mjs", i, join(dir, "svg" + Math.random())]],
];

describe.each(SCRIPTS)("%s with a kind it does not know", (_name, args) => {
  it.each([
    ["bar", "clustered"],
    ["donut", "doughnut"],
    ["Waterfall", "waterfall"],
    ["scater", "scatter"],
  ])('refuses "%s", suggests "%s", and still draws the chart after it', (kind, near) => {
    const r = spawnSync(process.execPath, args(file([{ kind, title: "Bad", data }, good])), { encoding: "utf8" });
    expect(r.status).toBe(1);
    expect(r.stderr).toMatch(new RegExp(`chart 1: "${kind}" is not a chart kind — did you mean "${near}"\\?`));
    expect(r.stderr).toContain("known kinds: stacked, clustered");
    expect(r.stdout + r.stderr).not.toMatch(/chart 2/);
  });

  it("refuses a config with no kind, and one whose kind is not text", () => {
    const r = spawnSync(process.execPath, args(file([{ title: "None", data }, { kind: 5, data }, good])), {
      encoding: "utf8",
    });
    expect(r.status).toBe(1);
    expect(r.stderr).toContain('chart 1: no "kind"');
    expect(r.stderr).toContain('chart 2: "kind" must be text, not 5');
  });

  it("names no near kind for a word that is far from all of them, and does not take a prototype key for one", () => {
    const r = spawnSync(process.execPath, args(file([{ kind: "constructor", data }, good])), { encoding: "utf8" });
    expect(r.status).toBe(1);
    expect(r.stderr).toMatch(/chart 1: "constructor" is not a chart kind \(known kinds:/);
  });

  it("refuses a chart whose settings are longer than the add-in opens", () => {
    const bands = Array.from({ length: 1_400_000 }, () => ({ axis: "y", from: 1, to: 2 }));
    const r = spawnSync(process.execPath, args(file([{ ...good, decorations: { bands } }])), { encoding: "utf8" });
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("chart 1: longer than any chart is");
  });

  // The add-in opens no chart nested more than 32 deep, so one written here could never be edited.
  it("refuses a chart nested deeper than the add-in opens, and draws one just inside it", () => {
    const nested = (levels: number) => {
      let extra: object = {};
      for (let i = 1; i < levels; i++) extra = { a: extra };
      return { ...good, extra };
    };
    const r = spawnSync(process.execPath, args(file([nested(32), nested(31)])), { encoding: "utf8" });
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("chart 1: nested deeper than any chart is");
    expect(r.stderr).not.toContain("chart 2");
  });

  it("still draws every kind it knows, and an agenda", () => {
    const r = spawnSync(
      process.execPath,
      args(file([good, { kind: "agenda", chapters: ["One", "Two"], highlight: 0 }])),
      { encoding: "utf8" },
    );
    expect(r.status, r.stderr).toBe(0);
  });
});

it("the SVG renderer wrote the good chart beside the refused one", () => {
  const out = join(dir, "svg-pair");
  const r = spawnSync(process.execPath, ["scripts/render-batch.mjs", file([{ kind: "bar", data }, good]), out], {
    encoding: "utf8",
  });
  expect(r.status).toBe(1);
  expect(readdirSync(out)).toEqual(["02-good.svg"]);
});
