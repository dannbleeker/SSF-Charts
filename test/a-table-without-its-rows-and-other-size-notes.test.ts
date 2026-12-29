import { describe, expect, it } from "vitest";
import { buildChart, describeChart } from "../src/core/chart";
import { MAX_CONFIG_PARTS, tooManyParts } from "../src/core/config-parts";
import { buildKpiTile } from "../src/core/elements";
import { drawsNothing, noMarksReason } from "../src/core/named-rows";
import { CHART_KINDS } from "../src/core/samples";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig, ChartData } from "../src/core/types";
import { cellText } from "../src/excel/cell-text";
import { shapeRefusal } from "../src/taskpane/config-check";
import { noMarksSentence, nothingDrawnSentence } from "../src/taskpane/no-marks";
import { dataToSheet } from "../src/taskpane/sheet-model";
import { chartClipNotes } from "../src/taskpane/sheet-budget";

const clipNotes = (data: ChartData) => chartClipNotes(data, dataToSheet(data).cells);

const chart = (kind: string, names: string[], more: object = {}): ChartConfig =>
  ({
    kind,
    width: 480,
    height: 300,
    data: { categories: ["T1", "T2"], series: names.map((name, i) => ({ name, values: [10 + i, 20 + i] })) },
    ...more,
  }) as unknown as ChartConfig;

describe("a gantt without the rows it draws from", () => {
  it.each([[["Start date", "End date"]], [["Start"]], [["End"]], [["Start", "Baseline end"]]])("%j: said", (names) => {
    const cfg = chart("gantt", names);
    const scene = buildChart(cfg);
    expect(drawsNothing(scene, cfg)).toBe(true);
    expect(noMarksSentence("drawn", scene, cfg)).toMatch(/Gantt chart needs rows named Start and End, or Milestone/);
  });
  it.each([[["start", " END "]], [["Milestone"]], [["Baseline start", "baseline end"]]])("%j: drawn", (names) => {
    const cfg = chart("gantt", names);
    expect(noMarksSentence("drawn", buildChart(cfg), cfg)).toBeNull();
  });
  it("no kind draws the same picture of a table of strange rows whatever is in it, and says nothing", () => {
    // (A tile map's regions, and not its rows, are read by name: its hint says that none matched.)
    for (const { kind } of CHART_KINDS.filter((k) => k.kind !== "tilemap")) {
      const cfg = chart(kind, ["Foo", "Bar"]);
      const other = chart(kind, ["Foo", "Bar"]);
      other.data.series[0].values = [90, 5];
      const said = noMarksSentence("drawn", buildChart(cfg), cfg) !== null;
      const same = JSON.stringify(buildChart(cfg).nodes) === JSON.stringify(buildChart(other).nodes);
      expect(same && !said, kind).toBe(false);
    }
  });
  it("in a batch it is counted by its reason", () => {
    expect(nothingDrawnSentence(new Map([["needs-task-rows", 1]]))).toBe(
      "Nothing was drawn for 1 chart — a Gantt chart needs rows named Start and End, or Milestone.",
    );
    const mixed = nothingDrawnSentence(
      new Map([
        ["no-values", 1],
        ["needs-xy-rows", 2],
        ["needs-task-rows", 1],
      ]),
    );
    expect(mixed).toMatch(/^Nothing was drawn for 4 charts — 1 has no values to draw, 2 are scatter/);
    expect(mixed).toMatch(/ and 1 is a Gantt chart without rows named Start and End, or Milestone\.$/);
    expect(noMarksReason(chart("gantt", ["A"]))).toBe("needs-task-rows");
  });
});

it("a scatter's columns are points and its rows no series; a gantt's are tasks", () => {
  expect(describeChart(chart("scatter", ["X", "Y", "Group"]))).toMatch(/\. 2 points: T1, T2\.$/);
  expect(describeChart(chart("bubble", ["X", "Y", "Size"]))).not.toContain("series");
  expect(describeChart(chart("gantt", ["Start", "End"]))).toContain("2 tasks: T1, T2");
});

it("a fall written with any dash, or a rise, before a currency no list holds", () => {
  const arrow = (delta: string) => buildKpiTile({ value: "1", delta }).nodes.find((n) => n.kind === "arrowhead");
  const down = arrow("-3");
  for (const delta of ["–R 3,00", "–Cg. 3", "—F CFA 3", "‑Cg. 3", "-Cg. 3"]) expect(arrow(delta), delta).toEqual(down);
});

describe("the notes on a config's size", () => {
  const data = (series: number, categories: number, long: number[]): ChartData =>
    ({
      categories: Array.from({ length: categories }, (_, i) => `c${i}`),
      series: Array.from({ length: series }, (_, i) => ({
        name: `S${i}`,
        values: Array.from({ length: categories + (long.includes(i) ? 2 : 0) }, () => 1),
      })),
    }) as ChartData;
  it("a window and a long series are both said", () => {
    const keys = clipNotes(data(30, 3000, [1])).map(([key]) => key);
    expect(keys).toHaveLength(2);
    expect(keys[0]).toContain("The sheet shows the first");
    expect(keys[1]).toContain("past the last category");
  });
  it("a series with no name is called by its number", () => {
    const nameless = { categories: ["a"], series: [{ name: "", values: [1, 2] }] };
    expect(clipNotes(nameless)[0][1]).toMatchObject({ name: '"Series 1"' });
  });
  it("every long series counts", () => {
    const [[key, params]] = clipNotes(data(3, 3, [0, 2]));
    expect(key).toContain("{more} more series");
    expect(params).toMatchObject({ name: '"S0"', more: 1 });
  });
});

it("a config of more parts than any chart has is refused wherever it is read", () => {
  const cfg = { ...chart("clustered", ["A"]), junk: Array.from({ length: MAX_CONFIG_PARTS }, () => ({})) };
  expect(tooManyParts(cfg)).toBe(true);
  expect(tooManyParts(chart("clustered", ["A"]))).toBe(false);
  expect(shapeRefusal(cfg, cfg)?.text).toMatch(/more parts in it/);
});

it("a month and year header reads the same however Excel spells its format", () => {
  const label = (code: string, shown = "Jan 26") => cellText(46037, code, shown, { label: true, date1904: false });
  for (const code of ["mmm yy", "mmm yy;@", "mmm\\ yy", "[$-409]mmm\\ yy;@"]) expect(label(code), code).toBe("Jan-26");
  expect(label("mmmm yy;@", "January 26")).toBe("January-26");
});

it("a treemap name too long for its tile is cut, not left out", () => {
  const cfg = {
    ...chart("treemap", ["S"]),
    data: {
      categories: [
        "Hardware enterprise segment number 1",
        "Hardware enterprise segment number 2",
        "Services enterprise segment 3",
      ],
      series: [{ name: "S", values: [30, 25, 20] }],
    },
  } as unknown as ChartConfig;
  cfg.width = 300;
  const names = buildChart(cfg).nodes.filter(
    (n): n is TextNode => n.kind === "text" && /^tile-\d+-label$/.test(n.name ?? ""),
  );
  expect(names).toHaveLength(3);
  expect(names.some((n) => n.text.endsWith("…"))).toBe(true);
});
