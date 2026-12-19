/**
 * The shapes `part-evidence.ts` accepts as a chart's own, from both sides.
 *
 * A name the engine emits that the grammar misses is an ORPHAN on the next Update
 * (the shape stays under the redraw); a name the grammar claims that a person
 * gives their own shape is a deletion the tag could force. The grammar is a closed
 * list of shapes, so both are checked here: everything the engine can emit
 * must match (a sweep of every kind and option, every literal name in the source,
 * and the names older builds drew), and the ordinary names people use must not.
 */
import { readdirSync, readFileSync, statSync } from "node:fs";
import { join } from "node:path";
import { describe, expect, it } from "vitest";
import { ENGINE_NAME_SHAPES, isEngineName } from "../src/render/part-evidence";
import { EUROPE_TILES, US_TILES, WORLD_TILES } from "../src/core/layout/tilemap-layouts";
import { allEngineNodeNames } from "./helpers/engine-node-names";

/** Every `name: "..."` / `name: `...`` literal in src/core, `${...}` holes as a number. */
function sourceNames(): string[] {
  const out: string[] = [];
  const walk = (dir: string) => {
    for (const f of readdirSync(dir)) {
      const full = join(dir, f);
      if (statSync(full).isDirectory()) walk(full);
      else if (f.endsWith(".ts")) {
        const text = readFileSync(full, "utf8");
        for (const m of text.matchAll(/\bname: ?[`"]([^`"\n]*)[`"]/g)) {
          const withHoles = m[1].replace(/\$\{[^}]*\}/g, "7");
          // A literal cut off at a quote inside a hole is not a whole name: the sweep covers those.
          if (!withHoles.includes("${")) out.push(withHoles);
        }
      }
    }
  };
  walk(join(__dirname, "..", "src", "core"));
  return out;
}

/** Names that are the demo deck's own slide text or data (a year, a series), or a name built from a parameter (`${prefix}-label`): never a part the source names whole. */
const DEMO_NAMES = /^(results|build-stamp$|host$|note$|subtitle$|s\d+$|[A-Z]|\d)/;

/** Names older builds of the add-in drew that the current source no longer does, read from its history. */
const LEGACY = [
  "bracket-3",
  "bracket-label-3",
  "bracket-tick-a-3",
  "bracket-tick-b-3",
  "bump-1-2",
  "bump-label-l-1",
  "bump-label-r-1",
  "bump-marker-1-2",
  "callout-box-1",
  "callout-tail-1",
  "callout-text-1",
  "cell-hb-1-2",
  "cell-hb-ring-1-2",
  "cell-trend-1-2",
  "col-head-3",
  "color-legend-3",
  "color-legend-max",
  "color-legend-min",
  "color-legend-title",
  "datamark",
  "dep-h-2",
  "dep-head-2",
  "dep-v-2",
  "dot-12-3",
  "error-2",
  "error-cap-hi-2",
  "error-cap-lo-2",
  "forecast-divider",
  "gantt-baseline-2",
  "glyph-1-2",
  "hole",
  "holiday-3",
  "legend-band",
  "legend-less",
  "legend-more",
  "legend-swatch",
  "legend-us",
  "legend-zero",
  "line-3-s1",
  "marginal-x-2",
  "marginal-y-2",
  "mean-2",
  "month-4",
  "quadrant-1",
  "quadrant-label-1",
  "quadrant-x",
  "quadrant-y",
  "range-2",
  "remark-2",
  "section-1",
  "slope-left-1",
  "slope-rail-1",
  "slope-right-1",
  "spacer-bridge-2",
  "spark-1-2",
  "spark-end-1",
  "spark-fill-1-2-3",
  "spark-label",
  "spark-last-1",
  "spark-max-1",
  "spark-min-1",
  "stem-1-2",
  "summary-2",
  "summary-cap-a-2",
  "summary-cap-b-2",
  "target-2",
  "target-gap-2",
  "target-gap-label-2",
  "tilemap-error",
  "today-label",
  "today-line",
  "total-3-s1",
  "trajectory-2",
  "trajectory-head-2",
  "trend",
  "trend-seg-2",
  "trend-stats",
  "value-line",
  "value-line-label",
  "weekday-2",
  "weekend-2",
  "x-line",
  "y-line",
];

describe("every name the engine can draw is one the grammar owns", () => {
  it("the sweep of every kind and option", () => {
    const names = allEngineNodeNames();
    const bad = [...names].filter(([n]) => !isEngineName(n)).map(([n, where]) => `${where}: ${n}`);
    expect(names.size).toBeGreaterThan(2000);
    expect(bad).toEqual([]);
  });

  it("every literal name in the engine's source", () => {
    const names = sourceNames().filter((n) => !DEMO_NAMES.test(n));
    expect(names.length).toBeGreaterThan(150);
    const bad = [...new Set(names)].filter((n) => !isEngineName(n));
    expect(bad).toEqual([]);
  });

  it("every region code of every tile map, however the tile is named", () => {
    const codes = [...Object.keys(US_TILES), ...Object.keys(EUROPE_TILES), ...Object.keys(WORLD_TILES)];
    const bad = codes
      .flatMap((c) => [`tile-${c}`, `tile-code-${c}`, `tile-value-${c}`, `glyph-${c}-2`])
      .filter((n) => !isEngineName(n));
    expect(bad).toEqual([]);
  });

  it("the names older builds drew", () => {
    expect(LEGACY.filter((n) => !isEngineName(n))).toEqual([]);
  });

  it("with the panel prefix and the live adders' suffixes", () => {
    for (const n of [
      "p2-seg-0-1",
      "p11-title",
      "bar-3-f1",
      "tick-4-l-e2",
      "seg-0-1-edge",
      "p0-bar-2-s3",
      "line-1-2-s0",
    ])
      expect(isEngineName(n), n).toBe(true);
  });
});

describe("the names people give their own shapes are not claimed", () => {
  const ordinary = [
    "body-text",
    "header-bar",
    "title-main",
    "line-1",
    "box-left",
    "section-header",
    "x-axis-label",
    "p2-notes",
    "label-note",
    "footnote-1",
    "legend-box",
    "group-photo",
    "grid-bg",
    "summary-box",
    "target-icon",
    "area-chart-bg",
    "p1-intro",
    "title-1",
    "value-prop",
    "step-title",
    "owner-name",
    "logo",
    "footer",
    "watermark",
    "company-logo",
    "background",
    "slide-number",
    "TextBox 7",
    "Rectangle 3",
    "Title 1",
    "tile-lowercase",
    "tile-DEUTSCH",
    "tile-D",
  ];
  it("none of them is a shape of the grammar", () => {
    expect(ordinary.filter(isEngineName)).toEqual([]);
  });

  it("the residual that IS claimed is exactly the bare engine names and a stem with its numbers", () => {
    // Documented in the header of part-evidence.ts: a user shape named EXACTLY like one of these can be deleted by a forged tag.
    for (const n of ["title", "footnote", "x-axis", "y-axis", "row-1", "step-2", "bar-3", "group-1", "line-1-2"])
      expect(isEngineName(n), n).toBe(true);
  });

  it("holds the shapes as a list a reviewer can read", () => {
    expect(ENGINE_NAME_SHAPES.length).toBeGreaterThan(200);
    expect(new Set(ENGINE_NAME_SHAPES).size).toBe(ENGINE_NAME_SHAPES.length);
  });

  it("tests a long hostile name in linear time", () => {
    const t0 = Date.now();
    for (let i = 0; i < 2000; i++) isEngineName("seg" + "-1".repeat(120));
    expect(Date.now() - t0).toBeLessThan(500);
  });
});
