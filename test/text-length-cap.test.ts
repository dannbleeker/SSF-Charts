import { describe, expect, it } from "vitest";
import { buildChart, normalizeConfig } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { MAX_NAME_CHARS } from "../src/core/authored-text";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** The cap, as the engine documents it (private to chart.ts: it is read here through what normalizeConfig does). */
const MAX_TEXT_CHARS = 2000;

const base = () =>
  ({ ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), width: 480, height: 300 }) as ChartConfig;

describe("text fields are capped", () => {
  it("cuts at 2,000 characters: one more is too many, 2,000 is not", () => {
    const cfg = base();
    cfg.title = "z".repeat(MAX_TEXT_CHARS + 1);
    const cut = normalizeConfig(cfg).title!;
    expect(cut).toHaveLength(MAX_TEXT_CHARS);
    expect(cut.endsWith("…")).toBe(true);
    cfg.title = "z".repeat(MAX_TEXT_CHARS);
    expect(normalizeConfig(cfg).title).toBe(cfg.title);
  });

  it("truncates every authored text field with an ellipsis", () => {
    const long = "x".repeat(100_000);
    const cfg = base();
    cfg.title = long;
    cfg.footnote = long;
    cfg.valueAxisTitle = long;
    cfg.data.categories[0] = long;
    cfg.data.series[0].name = long;
    cfg.decorations = {
      callouts: [{ text: long, category: 0 }],
      bands: [{ axis: "y", from: 0, to: 1, label: long }],
    };
    const n = normalizeConfig(cfg);
    const cap = "x".repeat(MAX_TEXT_CHARS - 1) + "…";
    expect(n.title).toBe(cap);
    expect(n.footnote).toBe(cap);
    expect(n.valueAxisTitle).toBe(cap);
    // The name of a row or a column is printed on every label that carries it, and holds less.
    const name = "x".repeat(MAX_NAME_CHARS - 1) + "…";
    expect(n.data.categories[0]).toBe(name);
    expect(n.data.series[0].name).toBe(name);
    expect(n.decorations!.callouts![0].text).toBe(cap);
    expect(n.decorations!.bands![0].label).toBe(cap);
  });

  it("leaves text at or under the cap untouched, as the same value", () => {
    const cfg = base();
    cfg.title = "y".repeat(MAX_TEXT_CHARS);
    const n = normalizeConfig(cfg);
    expect(n.title).toBe(cfg.title);
  });

  it("does not cut a surrogate pair in half", () => {
    const cfg = base();
    cfg.title = "a".repeat(MAX_TEXT_CHARS - 2) + "😀😀😀";
    const t = normalizeConfig(cfg).title!;
    expect(t.endsWith("…")).toBe(true);
    expect(/[\ud800-\udbff]…$/.test(t)).toBe(false);
  });

  it("builds a chart with a 1 MB title quickly", () => {
    const cfg = base();
    cfg.title = "T".repeat(1_000_000);
    const t0 = Date.now();
    const sc = buildChart(cfg);
    expect(Date.now() - t0).toBeLessThan(2000);
    expect(sc.nodes.some((n) => n.kind === "text" && (n as TextNode).name === "title")).toBe(true);
  });
});
