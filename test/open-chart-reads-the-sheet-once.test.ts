// @vitest-environment jsdom
import { beforeEach, describe, expect, it, vi } from "vitest";
import { bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";
import type { ChartConfig } from "../src/core/types";

/**
 * Opening a within-cap chart (256 series x 4096 categories, a few MB of tag) held the pane for
 * 8-22 s: `applyConfig` asks `currentConfig()` for the undo snapshot and again for the preview,
 * `doLoadSelection` a third time for its fingerprint, and every ask re-read the whole sheet
 * (~3.8 s). These tests count the READS, which do not move with the machine.
 */
const reads = vi.hoisted(() => ({ cells: [] as number[] }));

vi.mock("../src/taskpane/sheet-model", async (orig) => {
  const real = await orig<typeof import("../src/taskpane/sheet-model")>();
  return {
    ...real,
    sheetToData: (sheet: { cells: string[][] }, totals?: Set<number>) => {
      reads.cells.push(sheet.cells.length * (sheet.cells[0]?.length ?? 0));
      return real.sheetToData(sheet as never, totals);
    },
  };
});

const BIG = 5000;

function grid(rows: number, cols: number, seed = 0): ChartConfig {
  return {
    kind: "clustered",
    width: 480,
    height: 300,
    data: {
      categories: Array.from({ length: cols }, (_, c) => "c" + c),
      series: Array.from({ length: rows }, (_, r) => ({
        name: "s" + r,
        values: Array.from({ length: cols }, (_, c) => ((r * 7 + c * 3 + seed) % 50) + 1),
      })),
    },
  } as ChartConfig;
}

const bigReads = () => reads.cells.filter((n) => n >= BIG).length;

describe("opening a chart reads its sheet once", () => {
  beforeEach(async () => {
    installHost([makeSlide("s1")], []);
    await bootPane();
    reads.cells.length = 0;
  });

  it("applyConfig (undo snapshot, preview) and the fingerprint share one read of the new sheet", async () => {
    const { applyConfig } = await import("../src/taskpane/apply-config");
    const { paneFingerprint } = await import("../src/taskpane/selection-load");
    // A target, so the preview is drawn in the same call as it is on "Edit selected chart".
    const target = { slideId: "s1", shapeId: "sh1", left: 0, top: 0 };
    applyConfig(grid(100, 100), target as never);
    paneFingerprint();
    await sleep(150);
    expect(bigReads()).toBe(1);
  });

  it("a violin, which lists a colour picker per category, does not read the sheet again for their names", async () => {
    const { applyConfig } = await import("../src/taskpane/apply-config");
    const target = { slideId: "s1", shapeId: "sh1", left: 0, top: 0 };
    applyConfig({ ...grid(100, 100), kind: "violin" } as ChartConfig, target as never);
    await sleep(150);
    expect(document.querySelectorAll(".series-colors > label")).toHaveLength(100);
    expect(bigReads()).toBe(1);
  });

  it("the JSON box reads it once too, debounced preview included", async () => {
    const { applyConfig } = await import("../src/taskpane/apply-config");
    applyConfig(grid(100, 100), null);
    await sleep(250);
    expect(bigReads()).toBe(1);
  });
});

describe("the category names are the header row", () => {
  it("reads what sheetToData reads, down to a blank header cell and the empty-name marker", async () => {
    const { categoriesOf, sheetToData } = await import("../src/taskpane/sheet-model");
    const sheets = [
      {
        cells: [
          ["", "A", "", '""', "D"],
          ["x", "1", "2", "3", "4"],
        ],
      },
      {
        cells: [
          ["", "A", "B"],
          ["x", "1"],
        ],
      },
      { cells: [["only"]] },
      { cells: [] },
    ];
    for (const sheet of sheets) expect(categoriesOf(sheet)).toEqual(sheetToData(sheet).categories);
    expect(categoriesOf(sheets[0])).toEqual(["A", "", "", "D"]);
  });
});

describe("the read is never stale", () => {
  type Pane = typeof import("../src/taskpane/pane-state");
  let pane: Pane;
  let sheetToData: typeof import("../src/taskpane/sheet-model").sheetToData;

  beforeEach(async () => {
    installHost([makeSlide("s1")], []);
    await bootPane();
    pane = await import("../src/taskpane/pane-state");
    sheetToData = (await import("../src/taskpane/sheet-model")).sheetToData;
    pane.state.sheet = {
      cells: [
        ["", "A", "B", "C"],
        ["x", "1", "2", "3"],
        ["y", "4", "5", "6"],
        ["z", "=B2+1", "", "9"],
      ],
    };
    pane.state.kind = "clustered";
  });

  /** What the pane describes now against what a fresh read of the same cells says. */
  const agrees = () => {
    const got = pane.currentConfig().data;
    const want = sheetToData(pane.state.sheet);
    expect(JSON.stringify(got)).toBe(JSON.stringify(want));
    return got;
  };

  it("follows an edit in place, a typed formula's precedent, rows and columns coming and going", () => {
    agrees();
    pane.state.sheet.cells[1][1] = "20"; // a cell typed over; `=B2+1` depends on it
    expect(agrees().series[2].values[0]).toBe(21);
    pane.state.sheet.cells.push(["w", "7", "8", "9"]); // a row added
    expect(agrees().series).toHaveLength(4);
    pane.state.sheet.cells.pop(); // and taken away again
    expect(agrees().series).toHaveLength(3);
    pane.state.sheet.cells.forEach((r) => r.push("1")); // a column added
    expect(agrees().categories).toHaveLength(4);
    pane.state.sheet.cells[2][1] = ""; // a cell cleared
    expect(agrees().series[1].values[0]).toBeNull();
    pane.state.sheet.cells[0][1] = "Renamed"; // a header
    expect(agrees().categories[0]).toBe("Renamed");
    pane.state.sheet.cells[1][0] = "Renamed row"; // a series name
    expect(agrees().series[0].name).toBe("Renamed row");
  });

  it("follows a replaced sheet, the same cell text in a new array, and a swapped row", () => {
    agrees();
    pane.state.sheet = { cells: pane.state.sheet.cells.map((r) => r.slice()) };
    agrees();
    pane.state.sheet = {
      cells: [
        ["", "P", "Q"],
        ["m", "10", "11"],
      ],
    };
    expect(agrees().categories).toEqual(["P", "Q"]);
    const [head, a] = pane.state.sheet.cells;
    pane.state.sheet.cells[1] = ["n", "12", "13"];
    expect(agrees().series[0].name).toBe("n");
    pane.state.sheet.cells[1] = a;
    pane.state.sheet.cells[0] = head;
    expect(agrees().series[0].name).toBe("m");
  });

  it("asks for the waterfall's totals again when the kind becomes a waterfall", () => {
    pane.state.sheet = {
      cells: [
        ["", "a", "b", "t"],
        ["v", "5", "6", "e"],
      ],
    };
    pane.state.kind = "clustered";
    expect(pane.currentConfig().waterfall?.totalIndices).toBeUndefined();
    pane.state.kind = "waterfall";
    expect(pane.currentConfig().waterfall?.totalIndices).toEqual([2]);
    pane.state.kind = "clustered";
    expect(pane.currentConfig().waterfall?.totalIndices).toBeUndefined();
  });

  it("hands every caller its own copy: a colour or a value written into one is not in the next", () => {
    const first = pane.currentConfig();
    first.data.series[0].values[0] = 999;
    first.data.series[0].color = "#123456";
    first.data.categories[0] = "hijacked";
    const second = pane.currentConfig();
    expect(second.data.series[0].values[0]).toBe(1);
    expect(second.data.series[0].color).toBeUndefined();
    expect(second.data.categories[0]).toBe("A");
  });

  it("still lets a sheet it cannot read fail the way it did", () => {
    pane.state.sheet = { cells: [["", "A"], null as never] };
    expect(() => pane.currentConfig()).toThrow();
    pane.state.sheet = {
      cells: [
        ["", "A"],
        ["x", "1"],
      ],
    };
    expect(pane.currentConfig().data.series[0].values).toEqual([1]);
  });
});
