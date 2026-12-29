import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { textWidth } from "../src/core/scene";
// @ts-expect-error — a plain .mjs tool with no types.
import { check, shrink } from "../scripts/chart-sweep-checks.mjs";
// @ts-expect-error — a plain .mjs tool with no types.
import { configFor } from "../scripts/chart-sweep-gen.mjs";

/**
 * The settings sweep (`scripts/chart-sweep.mjs`) reports where a chart looks
 * wrong. A check that can never fire reads as a clean engine, so each one is
 * handed a scene with its defect in it and has to say so.
 */
const engine = { buildChart, textWidth, CHART_KINDS, sampleConfig };
type Node = Record<string, unknown>;
const text = (name: string, words: string, x: number, y: number, more: Node = {}): Node => ({
  kind: "text",
  name,
  text: words,
  x,
  y,
  w: 40,
  h: 14,
  fontSize: 10,
  color: "#0b0b0b",
  align: "center",
  valign: "middle",
  ...more,
});
const rect = (name: string, x: number, y: number, w: number, h: number, fill = "#2a78d6"): Node => ({
  kind: "rect",
  name,
  x,
  y,
  w,
  h,
  fill,
});

const column = {
  kind: "stacked",
  width: 700,
  height: 400,
  data: { categories: ["North"], series: [{ name: "Sales", values: [40] }] },
  decorations: {},
};
/** The findings on a chart whose scene is `nodes`, whatever the size asked for. */
const on = (nodes: Node[], cfg: object = column, drawn = { profile: "", longNames: false }): string[] =>
  check(cfg, { textWidth, buildChart: () => ({ width: 700, height: 400, nodes }) }, drawn).map(
    (f: { signature: string }) => f.signature,
  );

describe("the sweep's checks", () => {
  it("say nothing about a clean scene", () => {
    expect(on([rect("seg-0-0", 100, 100, 80, 200), text("label-0-0", "40", 120, 190, { color: "#ffffff" })])).toEqual(
      [],
    );
  });

  it.each([
    ["broken-text", [text("total-0", "NaN", 100, 100)]],
    ["negative-size", [rect("seg-0-0", 100, 100, -20, 10)]],
    ["outside-frame", [rect("seg-0-0", 690, 100, 40, 10)]],
    ["text-overlap", [text("label-0-0", "1234", 100, 100), text("total-0", "1234", 105, 103)]],
    ["covered", [text("total-0", "40", 100, 100), rect("callout-box-0", 100, 100, 40, 14, "#ffffff")]],
    ["low-contrast", [rect("seg-0-0", 100, 90, 80, 40), text("label-0-0", "40", 120, 100)]],
    [
      "line-through-number",
      [text("total-0", "4000", 100, 100), { kind: "line", name: "value-line-0", x1: 0, y1: 107, x2: 700, y2: 107 }],
    ],
    ["wrong-number", [text("total-0", "41", 100, 100)]],
  ])("report %s", (name, nodes) => {
    const cfg = name === "low-contrast" ? { ...column, kind: "waterfall" } : column;
    const scene = name === "low-contrast" ? [rect("bar-0", 100, 90, 80, 40, "#222222"), nodes[1]] : nodes;
    expect(on(scene as Node[], cfg).some((s) => s.startsWith(name as string))).toBe(true);
  });

  it("report a name or a value missing from a roomy chart of ordinary data", () => {
    const found = on([rect("seg-0-0", 100, 100, 80, 200)], column, { profile: "ordinary", longNames: false });
    expect(found).toContain("name-missing: stacked category name");
    expect(found).toContain("value-missing: stacked segment label");
  });

  it("report a crash rather than stopping the run", () => {
    const boom = {
      textWidth,
      buildChart: () => {
        throw new Error("boom");
      },
    };
    expect(check(column, boom)[0].signature).toBe("crash: stacked boom");
  });

  it("measure a 100% column against its positive cells, as the engine does", () => {
    const cfg = {
      ...column,
      kind: "stacked100",
      data: {
        categories: ["a"],
        series: [
          { name: "x", values: [-37] },
          { name: "y", values: [62] },
        ],
      },
    };
    expect(check(cfg, engine).filter((f: { check: string }) => f.check === "wrong-number")).toEqual([]);
  });
});

describe("the sweep's configs", () => {
  it("are the same for the same seed", () => {
    expect(configFor(7, engine)).toEqual(configFor(7, engine));
  });

  it("build without crashing, over every kind several times", () => {
    const crashed: string[] = [];
    for (let seed = 1; seed <= CHART_KINDS.length * 8; seed++) {
      const { cfg } = configFor(seed, engine);
      const found = check(cfg, engine).filter((f: { check: string }) => f.check === "crash");
      if (found.length) crashed.push(`seed ${seed}: ${found[0].signature}`);
    }
    expect(crashed).toEqual([]);
  });

  it("are cut down to what the finding needs", () => {
    // A fake engine whose chart is broken only while the footnote is there.
    const fake = {
      textWidth,
      buildChart: (c: { footnote?: string }) => ({
        width: 700,
        height: 400,
        nodes: c.footnote ? [text("footnote", "undefined", 100, 100)] : [],
      }),
    };
    const small = shrink(
      { ...column, footnote: "x", gapWidth: 20, decorations: { gridlines: true } },
      "broken-text: footnote",
      fake,
    );
    expect(small.footnote).toBe("x");
    expect(small.gapWidth).toBeUndefined();
    expect(small.decorations).toEqual({});
  });
});
