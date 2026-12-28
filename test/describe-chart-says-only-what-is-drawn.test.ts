import { describe, expect, it } from "vitest";
import { buildChart, describeChart } from "../src/core/chart";
import type { ChartConfig, ChartKind } from "../src/core/types";

const cfg = (kind: ChartKind, categories: string[], series: ChartConfig["data"]["series"]): ChartConfig => ({
  kind,
  width: 480,
  height: 300,
  data: { categories, series },
});

describe("describeChart lists only the categories a layout draws", () => {
  it.each(["pie", "doughnut", "treemap", "sunburst"] as ChartKind[])(
    "%s leaves out a zero, a negative and a blank category",
    (kind) => {
      const d = describeChart(
        cfg(kind, ["Kept", "Zero", "Negative", "Blank", "Also"], [{ name: "V", values: [5, 0, -3, null, 2] }]),
      );
      expect(d).toContain("2 categories: Kept, Also");
      expect(d).not.toMatch(/Zero|Negative|Blank/);
    },
  );

  it("a pie with nothing above zero names no category", () => {
    expect(describeChart(cfg("pie", ["A", "B"], [{ name: "V", values: [0, -1] }]))).toBe(
      "pie chart. 1 data series: V.",
    );
  });

  it("a column chart still counts a zero category", () => {
    expect(describeChart(cfg("clustered", ["A", "B"], [{ name: "V", values: [0, 1] }]))).toContain(
      "2 categories: A, B",
    );
  });
});

describe("describeChart says hierarchical names in words", () => {
  it("a sunburst and a nested treemap say the item in its group", () => {
    for (const kind of ["sunburst", "treemap"] as const) {
      const d = describeChart(cfg(kind, ["Phones | Mobile", "Phones | Tablet"], [{ name: "V", values: [3, 2] }]));
      expect(d).toContain("2 categories: Mobile in Phones, Tablet in Phones");
      expect(d).not.toContain("|");
    }
  });

  it("a cascade says the stage and its group, and leaves the drop label to the picture", () => {
    const d = describeChart(
      cfg(
        "cascade",
        ["Total contacts | | Contacts", "Answered | Dropped contacts | Contacts"],
        [{ name: "V", values: [9, 7] }],
      ),
    );
    expect(d).toContain("2 categories: Total contacts (Contacts), Answered (Contacts)");
    expect(d).not.toContain("|");
  });

  it("a Gantt says the activity and its owner, without the indent mark", () => {
    const d = describeChart(cfg("gantt", ["Design | Ann | note", "> Build | "], [{ name: "Start", values: [0, 1] }]));
    expect(d).toContain("2 categories: Design (Ann), Build");
    expect(d).not.toMatch(/\||>/);
  });
});

describe("describeChart calls observation rows observations", () => {
  const rows = (n: number) => Array.from({ length: n }, (_, i) => ({ name: `s${i + 1}`, values: [i + 1, i + 2] }));

  it("a violin counts observations", () => {
    expect(describeChart(cfg("violin", ["A", "B"], rows(10)))).toBe(
      "violin plot. 10 observations. 2 categories: A, B.",
    );
    expect(describeChart(cfg("violin", ["A", "B"], rows(1)))).toContain("1 observation.");
  });

  it("a raw-sample box plot counts observations; a five-number summary keeps its rows as series", () => {
    expect(describeChart(cfg("boxplot", ["A", "B"], rows(6)))).toContain("6 observations.");
    const summary = ["Min", "Q1", "Median", "Q3", "Max"].map((name) => ({ name, values: [1, 2] }));
    expect(describeChart(cfg("boxplot", ["A", "B"], summary))).toContain(
      "5 data series: Min, Q1, Median, Q3 and 1 more",
    );
  });
});

describe("describeChart on a Gantt with owner lanes describes the tasks", () => {
  it("names each task with its owner, and no lane header, indent mark or data series", () => {
    const scene = buildChart({
      kind: "gantt",
      width: 560,
      height: 320,
      gantt: { lanes: "owner" },
      data: {
        categories: ["Spec | Ann", "Build | Bob", "Review | Ann", "Ship | Bob"],
        series: [
          { name: "Start", values: [1, 3, 5, 7] },
          { name: "End", values: [3, 5, 7, 9] },
        ],
      },
    });
    expect(scene.desc).toContain("4 categories: Spec (Ann), Build (Bob), Review (Ann), Ship (Bob)");
    expect(scene.desc).not.toMatch(/>|data series/);
  });
});

describe("a treemap's description counts the tiles the layout drew", () => {
  it("leaves out a tile a hairline group has no room for", () => {
    // Group G0's total is 0.00001 of 136: a strip too thin for a tile, so the layout skips it. The config alone says
    // three categories are above zero; the scene holds two tiles.
    const scene = buildChart({
      kind: "treemap",
      width: 480,
      height: 300,
      data: {
        categories: ["G2 | I0", "G0 | I1", "G2 | I2", "G1 | I3", "G0 | I4"],
        series: [{ name: "V", values: [67, 0.00001, -3, 69, -3] }],
      },
    } as ChartConfig);
    expect(scene.nodes.filter((n) => n.kind === "rect" && /^tile-\d+$/.test(n.name ?? ""))).toHaveLength(2);
    expect(scene.desc).toBe("treemap. 1 data series: V. 2 categories: I0 in G2, I3 in G1.");
  });

  it("leaves out a tile drawn with no height", () => {
    // 0.0001 of 1500 at 300x200 is a sliver the layout gives no room (its rect is 0 high); the zero is no tile at all.
    const scene = buildChart({
      kind: "treemap",
      width: 300,
      height: 200,
      data: { categories: ["A", "B", "C", "D"], series: [{ name: "V", values: [1000, 500, 0.0001, 0] }] },
    } as ChartConfig);
    expect(scene.nodes.filter((n) => n.kind === "rect" && /^tile-\d+$/.test(n.name ?? "") && n.h > 0)).toHaveLength(2);
    expect(scene.desc).toBe("treemap. 1 data series: V. 2 categories: A, B.");
  });

  it.each(["line", "area"] as const)("does not count the two band rows of a %s chart as series", (kind) => {
    const series = ["V", "Band low", "Band high"].map((name, i) => ({ name, values: [2 + i, 3 + i] }));
    const { desc } = buildChart({
      kind,
      width: 400,
      height: 300,
      data: { categories: ["a", "b"], series },
    } as ChartConfig);
    expect(desc).toContain("1 data series: V.");
  });
});
