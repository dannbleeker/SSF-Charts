import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { cutLabel, type SceneNode, type TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const texts = (nodes: SceneNode[], name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && name.test(n.name ?? ""));

const chart = (
  kind: ChartConfig["kind"],
  categories: string[],
  series: [string, (number | null)[]][],
  more: Partial<ChartConfig> = {},
): ChartConfig => ({
  kind,
  width: 480,
  height: 300,
  data: { categories, series: series.map(([name, values]) => ({ name, values })) },
  ...more,
});

describe("a label of a name and a number", () => {
  it("is cut in its name", () => {
    expect(cutLabel("Marketing department 1,200", "1,200", 10, false, 80)).toMatch(/^Mark.*… 1,200$/);
    expect(cutLabel("1,200 Marketing department", undefined, 10, false, 80)).toMatch(/^1,200 Mark.*…$/);
    expect(cutLabel("Marketing department 1,200", "1,200", 10, false, 30)).toBe("1,200");
  });

  it("keeps the number at both ends of a slope", () => {
    const cfg = chart(
      "line",
      ["2024", "2025"],
      [
        ["Northern European distribution region incl. Baltics", [1234, 1500]],
        ["Southern European distribution region incl. Balkans", [900, 700]],
      ],
      { width: 300, height: 220, decorations: { slope: true } },
    );
    const said = texts(buildChart(cfg).nodes, /^slope-(left|right)-/).map((t) => t.text);
    expect(said).toHaveLength(4);
    for (const number of ["1,234", "1,500", "900", "700"]) expect(said.join("|")).toContain(`… ${number}`);
  });

  it.each(["line", "butterfly", "waterfall"] as const)("keeps it on a %s chart", (kind) => {
    const names = ["Marketing department", "Finance department", "Information technology department"];
    const cfg = chart(
      kind,
      names,
      [["A", [12, 40, 90]], ...(kind === "waterfall" ? [] : [["B", [50, 40, 70]] as [string, number[]]])],
      {
        width: 300,
        height: 220,
        horizontal: kind === "waterfall",
        decorations: { labelContent: ["category", "value"] },
      },
    );
    const labels = texts(buildChart(cfg).nodes, /^label-/);
    expect(labels.length).toBeGreaterThan(1);
    for (const t of labels) expect(t.text).toMatch(/\d$/);
    expect(
      labels.every((t) => !("number" in t)),
      "what the text says of itself does not reach the renderers",
    ).toBe(true);
  });
});

describe("a chart with little room keeps every number", () => {
  it.each([8, 10, 12])("in a table of %i sparklines", (rows) => {
    const cfg = chart(
      "line",
      ["Jan", "Feb", "Mar"],
      Array.from({ length: rows }, (_, i) => [`Row ${i}`, [100 + i, 101 + i, 105 + i]]),
      { decorations: { sparkline: true }, multiples: { columns: 1 } },
    );
    const { nodes } = buildChart(cfg);
    expect(texts(nodes, /spark-label$/)).toHaveLength(rows);
    expect(texts(nodes, /spark-end-\d+$/)).toHaveLength(rows);
  });

  it.each([
    [480, 300, 15],
    [400, 200, 12],
    [300, 160, 12],
  ])("at the ends of a butterfly's bars, at %i by %i with %i rows", (width, height, rows) => {
    const ages = Array.from({ length: rows }, (_, i) => `${5 * i}–${5 * i + 4}`);
    const cfg = chart(
      "butterfly",
      ages,
      [
        ["Women", ages.map((_, i) => 2750000 - i * 180001)],
        ["Men", ages.map((_, i) => 2877362 - i * 90001)],
      ],
      { width, height },
    );
    const labels = texts(buildChart(cfg).nodes, /^label-/);
    expect(labels).toHaveLength(2 * rows);
    for (const t of labels) expect(t.text).toMatch(/^\d{1,3}(,\d{3}){1,2}$/);
  });
});

describe("a name beside its mark", () => {
  it.each(["stacked", "stacked100", "area", "mekko"] as const)(
    "stands in the order of the stack where the last column of a %s chart is blank",
    (kind) => {
      const order = (last: (number | null)[], more: Partial<ChartConfig> = {}) =>
        texts(
          buildChart(
            chart(
              kind,
              ["2023", "2024", "2025"],
              [
                ["Licences", [42, 55, last[0]]],
                ["Services", [28, 30, last[1]]],
                ["Hardware", [14, 25, last[2]]],
              ],
              more,
            ),
          ).nodes,
          /^series-label-/,
        )
          .sort((a, b) => a.y - b.y)
          .map((t) => t.text);
      const down = ["Hardware", "Services", "Licences"];
      for (const last of [
        [null, null, 30],
        [20, null, null],
        [20, 0, 0],
      ])
        expect(order(last)).toEqual(down);
      expect(order([null, null, 30], { segmentOrder: "reverse" }).slice(-2)).toEqual(["Services", "Hardware"]);
    },
  );

  it("starts past a milestone on the last day of a Gantt chart", () => {
    const { nodes } = buildChart(
      chart(
        "gantt",
        ["Design|Eva|on track", "Build|Bob|late", "Go-live|Dan|Board sign-off"],
        [
          ["Start", [1, 3, null]],
          ["End", [4, 8, null]],
          ["Milestone", [null, null, 12]],
        ],
        { width: 480, height: 200 },
      ),
    );
    const dot = nodes.find((n) => n.kind === "ellipse" && /^milestone/.test(n.name ?? ""));
    const owner = texts(nodes, /^owner-2$/)[0];
    expect(dot?.kind === "ellipse" && owner.x >= dot.cx + dot.rx).toBe(true);
  });

  it.each(["pie", "doughnut"] as const)("keeps off the label across the middle of a %s", (kind) => {
    const { nodes } = buildChart(chart(kind, ["Benelux", "EMEA", "Rest", "More"], [["S", [0.2, 60, 39.6, 0.2]]]));
    const [right] = texts(nodes, /^label-0$/);
    const [left] = texts(nodes, /^label-3$/);
    expect(right.x - (left.x + left.w)).toBeGreaterThan(5);
  });
});
