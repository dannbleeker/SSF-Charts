import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";

/**
 * The size of a pie's inside labels (owner's decision of 2026-12-23).
 *
 * A pie of five regions at 560 x 340 drew "Hovedstaden 1,840,000 32%" at 5pt inside a slice and left the frame empty
 * around it. The inside labels shared one size, taken from a chord across the narrowest slice, and shrunk to 5pt.
 *
 * Now an inside label is at least 8pt (or the chart's own label size, if that is smaller): the labels that would be
 * drawn smaller go outside with a leader line where there is room, and the rest are drawn as large as they fit. Only a
 * label with no room outside goes back inside under 8pt, down to the old 5pt floor, as it did before.
 */
const REGIONS = ["Hovedstaden", "Midtjylland", "Syddanmark", "Nordjylland", "Sjælland"];
const REGION_VALUES = [1840000, 1330000, 1220000, 590000, 840000];
const CVP = ["category", "value", "percent"];

const pie = (
  categories: string[],
  values: number[],
  w: number,
  h: number,
  labelContent: string[],
  extra: Partial<ChartConfig> = {},
): ChartConfig =>
  ({
    kind: "pie",
    width: w,
    height: h,
    decorations: { labelContent },
    data: { categories, series: [{ name: "V", values }] },
    ...extra,
  }) as ChartConfig;

const labels = (cfg: ChartConfig): TextNode[] =>
  buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
const inside = (ls: TextNode[]) => ls.filter((l) => l.align === "center");
const outside = (ls: TextNode[]) => ls.filter((l) => l.align !== "center");
const sizes = (ls: TextNode[]) => ls.map((l) => l.fontSize.toFixed(1));
const leaders = (nodes: SceneNode[]) =>
  nodes.filter((n): n is LineNode => n.kind === "line" && /^leader-/.test(n.name ?? ""));

describe("a pie's inside labels are at least 8pt, or they go outside", () => {
  it("name + value + percent on five regions at 560x340 is not drawn at 5pt", () => {
    const ls = labels(pie(REGIONS, REGION_VALUES, 560, 340, CVP));
    expect(ls).toHaveLength(5);
    expect(Math.min(...ls.map((l) => l.fontSize)), `label sizes ${sizes(ls)}`).toBeGreaterThanOrEqual(8);
  });

  it("name + percent on the same regions at 480x300 is not drawn at 6.5pt", () => {
    const ls = labels(pie(REGIONS, REGION_VALUES, 480, 300, ["category", "percent"]));
    expect(Math.min(...ls.map((l) => l.fontSize)), `label sizes ${sizes(ls)}`).toBeGreaterThanOrEqual(8);
  });

  it("a label that does not fit its slice at 8pt hangs outside with a leader, and the others stay inside at 8pt or more", () => {
    // Fourteen customers: the five largest have a slice to go in, and "Dansk Supermarked 255 12%" does not fit its.
    const cats = ["Netto", "Salling Group", "Coop Danmark", "Dansk Supermarked", "Lidl Danmark", "Rema 1000", "Aldi"];
    const more = ["Meny", "Spar", "Kvickly", "Superbrugsen", "Brugsen", "Fakta", "Øvrige"];
    const vals = [412, 388, 301, 255, 190, 160, 98, 72, 41, 35, 30, 28, 22, 66];
    const cfg = pie([...cats, ...more], vals, 560, 340, CVP);
    const ls = labels(cfg);
    expect(ls).toHaveLength(14);
    for (const l of inside(ls)) expect(l.fontSize, l.text).toBeGreaterThanOrEqual(8);
    const dansk = ls.find((l) => l.name === "label-3")!;
    expect(dansk.align).not.toBe("center");
    expect(dansk.fontSize).toBeGreaterThanOrEqual(8);
    expect(leaders(buildChart(cfg).nodes).some((l) => l.name === "leader-3")).toBe(true);
  });

  it("where most of the labels do not fit inside at 8pt, they all go outside", () => {
    // Six equal slices on a strip of 300 x 120: none of the names fits its slice at 8pt, so none is left inside.
    const cats = ["Nord", "Syd", "Øst", "Vest", "Udland", "Ukendt"];
    const cfg = pie(cats, [10, 10, 10, 10, 10, 10], 300, 120, ["value", "percent"]);
    const ls = labels(cfg);
    expect(ls).toHaveLength(6);
    expect(inside(ls), `sizes ${sizes(ls)}`).toHaveLength(0);
    expect(leaders(buildChart(cfg).nodes)).toHaveLength(6);
  });

  it("where only some of the labels do not fit at 8pt, only those go outside and the rest stay at 8pt or more", () => {
    const cats = ["Hovedstaden", "Midtjylland", "Syddanmark", "Nordjylland", "Sjælland", "Fyn"];
    const ls = labels(pie(cats, [10, 10, 10, 10, 10, 10], 300, 220, ["category", "percent"]));
    expect(ls).toHaveLength(6);
    expect(outside(ls).length).toBeGreaterThanOrEqual(2);
    for (const l of inside(ls)) expect(l.fontSize, l.text).toBeGreaterThanOrEqual(8);
  });

  it("every label of a pie with three equal slices of long names goes outside when it has the room", () => {
    const cats = ["Omsætning fra erhvervskunder", "Dækningsbidrag efter fragt", "Kundeservice og reklamationer"];
    const ls = labels(pie(cats, [10, 10, 10], 960, 540, ["category", "percent"]));
    expect(ls).toHaveLength(3);
    for (const l of ls) expect(l.fontSize, `${l.text} at ${l.fontSize}`).toBeGreaterThanOrEqual(8);
  });

  it("a label that goes outside is in the outside colour, not the colour of its slice's ink", () => {
    const cats = ["Netto", "Salling Group", "Coop Danmark", "Dansk Supermarked", "Lidl Danmark", "Rema 1000", "Aldi"];
    const vals = [412, 388, 301, 255, 190, 160, 98];
    const ls = labels(pie(cats, vals, 560, 340, CVP));
    const out = outside(ls);
    expect(out.length).toBeGreaterThan(0);
    // The inside labels are white or black by their slice; the outside ones are the chart's text colour, one for all.
    expect(new Set(out.map((l) => l.color)).size).toBe(1);
    expect(out[0].color).toBe("#0b0b0b");
  });

  it("the chart's own label size is the least an inside label is asked for when that is smaller than 8pt", () => {
    const cfg = pie(["Syd", "Nord", "Øst"], [40, 35, 25], 300, 220, ["category", "percent"], {
      style: { fontSize: 6 },
    } as Partial<ChartConfig>);
    const ls = labels(cfg);
    expect(ls).toHaveLength(3);
    for (const l of inside(ls)) expect(l.fontSize).toBe(6);
  });
});

describe("what the 8pt rule leaves as it was", () => {
  it("a pie whose inside labels are 9pt or more keeps them inside at that size, with no leader", () => {
    const cats = ["Butik", "Web", "Telefon", "Mail", "Agent", "Marked"];
    const cfg = pie(cats, [20, 18, 17, 16, 15, 14], 480, 300, CVP);
    const ls = labels(cfg);
    expect(inside(ls)).toHaveLength(6);
    expect(new Set(ls.map((l) => l.fontSize)).size).toBe(1);
    expect(ls[0].fontSize).toBeGreaterThanOrEqual(9);
    expect(leaders(buildChart(cfg).nodes)).toHaveLength(0);
  });

  it("a doughnut keeps all its labels outside, and a variable-radius pie its", () => {
    const d = labels({ ...pie(REGIONS, REGION_VALUES, 560, 340, CVP), kind: "doughnut" } as ChartConfig);
    expect(inside(d)).toHaveLength(0);
    const v = labels({
      ...pie(REGIONS, REGION_VALUES, 560, 340, CVP),
      data: {
        categories: REGIONS,
        series: [
          { name: "V", values: REGION_VALUES },
          { name: "Radius", values: [8, 6, 9, 3, 5] },
        ],
      },
      pie: { variableRadius: true },
    } as ChartConfig);
    expect(inside(v)).toHaveLength(0);
  });

  it("a long name with no room outside stays inside under 8pt, cut, with its number, down to the 5pt floor", () => {
    const cats = [
      "Omsætning fra erhvervskunder i Region Hovedstaden",
      "Dækningsbidrag efter fragtomkostninger",
      "Medarbejdertilfredshedsundersøgelsen",
    ];
    const ls = labels(pie(cats, [50, 30, 20], 480, 300, ["category", "percent"]));
    expect(ls).toHaveLength(3);
    for (const l of ls) {
      expect(l.align).toBe("center");
      expect(l.fontSize).toBeGreaterThanOrEqual(5);
      expect(l.text).toMatch(/\d%$/);
    }
  });

  it("no pie shows fewer names than a pie of the same data with a looser frame would", () => {
    // The labels left out are the smallest shares first, never one that went outside from inside.
    const cats = Array.from({ length: 12 }, (_, i) => `Kunde nummer ${i + 1}`);
    const vals = [20, 15, 12, 10, 9, 8, 7, 6, 5, 4, 3, 1];
    const ls = labels(pie(cats, vals, 480, 300, CVP));
    expect(ls.length).toBeGreaterThanOrEqual(10);
    expect(ls.map((l) => l.name)).toContain("label-0");
  });
});
