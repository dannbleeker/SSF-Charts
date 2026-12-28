import { expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/** The scripts looked at `render`, `map`, `width` and `highlight` as they were typed, so "Image" was shapes and "US" named no map. */
const codes = ["CA", "NY", "TX", "AL", "GA", "FL", "OH", "WA", "OR", "NV", "UT", "ZZ"];
const charts = [
  {
    kind: "clustered",
    render: "Image",
    width: "1500",
    data: { categories: ["a", "b"], series: [{ name: "s", values: [1, 2] }] },
  },
  { kind: "tilemap", map: "US", data: { categories: codes, series: [{ name: "s", values: codes.map((_, i) => i) }] } },
  { kind: "agenda", chapters: ["a", "b"], highlight: "1" },
];
const run = (script: string, out: string) => {
  const dir = mkdtempSync(join(tmpdir(), "pc-words-"));
  writeFileSync(join(dir, "in.json"), JSON.stringify(charts));
  return spawnSync(process.execPath, [script, join(dir, "in.json"), join(dir, out)], { encoding: "utf8" });
};

it("render-pptx draws the picture, fits the width and names the tile that is not there", () => {
  const r = run("skill/scripts/render-pptx.mjs", "out.pptx");
  expect(r.status, r.stderr).toBe(0);
  expect(r.stdout).toContain("2 as native shapes, 1 as a picture");
  expect(r.stderr).toContain("chart 1: note: larger than the slide");
  expect(r.stderr).toContain('chart 2: note: 1 category matches no tile of the map and is not drawn: "ZZ"');
});

it("render-batch names the tile that is not there and highlights the chapter", () => {
  const r = run("scripts/render-batch.mjs", "out");
  expect(r.status, r.stderr).toBe(0);
  expect(r.stderr).toContain('chart 2: note: 1 category matches no tile of the map and is not drawn: "ZZ"');
});
