import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { buildChart } from "../src/core/chart";
import { tilemapGrid, tilemapUnmatched } from "../src/core/layout/tilemap-layouts";
import type { ChartConfig } from "../src/core/types";

/**
 * A tile map dropped a category that names no tile without a word, and read UK and EL (the codes the UK and Greece go by
 * in many sheets) as no tile at all. UK and EL are read as GB and GR; the rest are named, in the engine and in both scripts.
 */
const map = (categories: string[], over: Partial<ChartConfig> = {}): ChartConfig => ({
  kind: "tilemap",
  width: 480,
  height: 320,
  map: "europe",
  data: { categories, series: [{ name: "S", values: categories.map((_, i) => 10 + i) }] },
  ...over,
});
const tiles = (cfg: ChartConfig) =>
  buildChart(cfg)
    .nodes.map((n) => /^tile-([A-Z]+)$/.exec(n.name ?? "")?.[1])
    .filter((c): c is string => !!c);

describe("tile map codes", () => {
  it("reads UK as GB and EL as GR, in any case and with spaces", () => {
    const cfg = map(["uk", " EL ", "DE", "FR"]);
    expect(tilemapUnmatched(cfg)).toEqual([]);
    const s = buildChart(cfg);
    const fill = (code: string) => s.nodes.find((n) => n.kind === "rect" && n.name === `tile-${code}`);
    const grey = (code: string) => (fill(code) as { fill: string }).fill;
    // A tile with a value is coloured on the ramp, one without is the grey "no data" tile.
    expect(grey("GB")).not.toBe(grey("ES"));
    expect(grey("GR")).not.toBe(grey("ES"));
  });

  it("names the categories that match no tile", () => {
    expect(tilemapUnmatched(map(["DE", "FR", "Germany", "XX", "", "UK"]))).toEqual(["Germany", "XX"]);
  });

  it("names every category of an explicit map that matches none, which was said nowhere", () => {
    expect(tilemapUnmatched(map(["XX", "YY"], { map: "europe" }))).toEqual(["XX", "YY"]);
  });

  it("is silent when every category is drawn, for another kind, and when the chart says it itself", () => {
    expect(tilemapUnmatched(map(["DE", "FR"]))).toEqual([]);
    expect(tilemapUnmatched({ ...map(["Germany"]), kind: "clustered" })).toEqual([]);
    // No map pinned and none found: the chart's own "Too few codes" line is the answer.
    expect(tilemapUnmatched(map(["Germany", "France"], { map: undefined }))).toEqual([]);
    expect(tiles(map(["DE"]))).toContain("DE");
  });

  it("reads a config that is not text without throwing", () => {
    // A cell with nothing in it names nothing.
    expect(tilemapUnmatched({ ...map(["DE"]), data: { categories: [7, null] as never, series: [] } })).toEqual(["7"]);
  });
});

const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB) && readFileSync(LIB, "utf8").includes("tilemapGrid")) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180_000);

const dir = mkdtempSync(join(tmpdir(), "pc-tilemap-"));
const SCRIPTS = [
  ["render-pptx.mjs", "skill/scripts/render-pptx.mjs", (n: string) => join(dir, `${n}.pptx`)],
  ["render-batch.mjs", "scripts/render-batch.mjs", (n: string) => join(dir, `${n}-svg`)],
] as const;

describe.each(SCRIPTS)("%s", (_name, script, out) => {
  const run = (n: string, cfg: ChartConfig) => {
    const file = join(dir, `${n}.json`);
    writeFileSync(file, JSON.stringify(cfg));
    return spawnSync(process.execPath, [script, file, out(n)], { encoding: "utf8", cwd: process.cwd() });
  };

  it("names the first few categories that match no tile, and how many", () => {
    const r = run("some", map(["DE", "FR", "Germany", "XX", "Spain", "Italia", "Polska"]));
    expect(r.status).toBe(0);
    expect(r.stderr).toContain(
      'chart 1: note: 5 categories match no tile of the map and are not drawn: "Germany", "XX", "Spain", and 2 more',
    );
  });

  it("refuses a chart whose codes name no map, which drew one line of text and reported success", () => {
    const r = run("none", map(["DE", "FR", "ZZ"], { map: undefined }));
    expect(r.status).not.toBe(0);
    expect(r.stderr).toContain("too few of the categories are codes of one map");
  });

  it("names the codes of the map that was set, and no other's", () => {
    const world = run("world", map(["NA", "DE"], { map: "world" })).stderr;
    expect(world).toContain("by region (NA, LATAM");
    expect(world).not.toMatch(/ISO|postal/);
    const us = run("us", map(["CA", "XX"], { map: "us" })).stderr;
    expect(us).toContain("by US postal code");
    expect(us).not.toContain("UK");
  });

  it("names the codes of the grid that is drawn, where the codes overrule the map that was set", () => {
    const r = run("other", map(["TX", "NY", "WA", "OH", "FL", "TN", "WY", "NV", "AZ", "OR", "ZZ"], { map: "europe" }));
    expect(r.stderr).toContain('"ZZ" — tiles are named by US postal code');
  });

  it.each(["utf-16le", "utf-16be", "utf-8"])("reads a config saved as %s with a byte-order mark", (code) => {
    const file = join(dir, `${code}.json`);
    const wide = Buffer.from("\ufeff" + JSON.stringify(map(["DE", "Østrig"])), code === "utf-8" ? "utf8" : "utf16le");
    writeFileSync(file, code === "utf-16be" ? wide.swap16() : wide);
    const r = spawnSync(process.execPath, [script, file, out(code)], { encoding: "utf8", cwd: process.cwd() });
    expect(r.stderr).toContain('"Østrig"');
    expect(r.status).toBe(0);
  });

  it("reads a config in the Windows code page, which PowerShell's Set-Content writes", () => {
    const file = join(dir, "ansi.json");
    writeFileSync(file, Buffer.from(JSON.stringify(map(["DE", "Østrig"])), "latin1"));
    const r = spawnSync(process.execPath, [script, file, out("ansi")], { encoding: "utf8", cwd: process.cwd() });
    expect(r.stderr).toContain('"Østrig"');
  });

  it("marks a value it cuts short", () => {
    const r = run("cut", { ...map(["DE"]), kind: { name: "clustered chart of the quarterly sales" } } as never);
    expect(r.stderr).toContain('{"name":"clustered chart of the quarterl… — known kinds');
  });

  it("says nothing of a map that is fully matched, UK and EL included", () => {
    const r = run("all", map(["UK", "EL", "DE"]));
    expect(r.status).toBe(0);
    expect(r.stderr).not.toContain("match no tile");
  });
});

it("columns left empty have no say in whose map it is", () => {
  const states = ["AK", "TX", "CA", "NY", "FL", "DE"];
  const blanks = ["", " ", "", "", "", "", ""];
  for (const pin of ["europe", undefined] as const) {
    const cfg = map([...states, ...blanks], { map: pin });
    expect(tilemapGrid(cfg)).toBe("us");
    expect(tilemapUnmatched(cfg)).toEqual([]);
  }
  expect(tilemapGrid(map(["", ""]))).toBe("europe");
});
