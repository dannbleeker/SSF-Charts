import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { buildChart, clampDim, normalizeConfig } from "../src/core/chart";
import { normalizeDeckStyle } from "../src/core/deck-style";
import { sampleConfig } from "../src/core/samples";
import { estimateOfficeShapes } from "../src/core/scene";
import { DEMO_SHAPE_BUDGET } from "../src/render/demo-deck";
import { NO_SLIDE_NEEDED_IDS } from "../src/render/host-probe";
import { ROUTINE_SCENARIO_NAMES } from "../src/taskpane/selftest";
import { sheetToData } from "../src/taskpane/sheet-model";

/**
 * A number written in a doc is a claim about a constant in the code. Each test
 * here reads the number out of the doc and compares it with the code, so the
 * doc cannot drift quietly when the constant moves. Where a doc used to state a
 * count that nothing pinned (the self-test's "twelve"), the doc now states none
 * and the test pins the structure it does state instead.
 */
const read = (p: string) => readFileSync(p, "utf8");
const manual = read("docs/MANUAL.md");
const readme = read("README.md");
const ref = read("skill/reference.md");
const html = read("src/taskpane/taskpane.html");

const shapes = (kind: Parameters<typeof sampleConfig>[0]) => estimateOfficeShapes(buildChart(sampleConfig(kind)));

describe("the picture threshold and the per-kind shape counts", () => {
  it("MANUAL and README quote the budget the code uses", () => {
    expect(manual).toContain(`past ${DEMO_SHAPE_BUDGET} shapes`);
    expect(readme).toContain(`past ${DEMO_SHAPE_BUDGET} shapes`);
  });

  it("MANUAL's native shape counts are what the default-size samples measure", () => {
    const counts = {
      "tile map": shapes("tilemap"),
      "area chart": shapes("area"),
      waffle: shapes("waffle"),
      sunburst: shapes("sunburst"),
      violin: shapes("violin"),
    };
    expect(manual).toContain(
      `a tile map is ${counts["tile map"]} native shapes and an area chart ${counts["area chart"]},\nwhere a waffle is ${counts.waffle}, a sunburst ${counts.sunburst} and a violin ${counts.violin}.`,
    );
  });

  it("the kinds MANUAL calls native are within budget and the gated ones are over it", () => {
    for (const k of ["waffle", "sunburst", "violin"] as const) expect(shapes(k)).toBeLessThanOrEqual(DEMO_SHAPE_BUDGET);
    for (const k of ["tilemap", "area"] as const) expect(shapes(k)).toBeGreaterThan(DEMO_SHAPE_BUDGET);
  });
});

describe("Limits", () => {
  it("the frame clamp is 7,199pt, as MANUAL and reference.md say", () => {
    expect(clampDim(1e9, 480)).toBe(7199);
    expect(manual).toContain("**7,199pt**");
    expect(ref).toContain("clamped to 7199");
  });

  it("the font clamp is 2..2000pt, as MANUAL and reference.md say", () => {
    const fs = (v: number) =>
      normalizeConfig({
        kind: "stacked",
        data: { categories: ["a"], series: [{ name: "s", values: [1] }] },
        style: { fontSize: v },
      } as never).style?.fontSize;
    expect(fs(1e9)).toBe(2000);
    expect(fs(0.5)).toBe(2);
    expect(manual).toContain("**2 to 2,000pt**");
    expect(ref).toContain("clamped to 2..2000pt");
  });

  it("a deck-stored style keeps 48 colours and MANUAL says so beside the import's 64", () => {
    const p = Array.from({ length: 64 }, (_, i) => `#${(i + 4096).toString(16).padStart(6, "0")}`);
    expect(normalizeDeckStyle({ palette: p }).palette!.length).toBe(48);
    expect(manual).toContain("first 64 colours");
    expect(manual).toContain("presentation keeps at most 48");
  });
});

describe("the other bucket default", () => {
  const drawnSeries = (max?: number) => {
    const series = Array.from({ length: 9 }, (_, i) => ({ name: `s${i}`, values: [i + 1, i + 2] }));
    const cfg: any = {
      kind: "stacked",
      width: 480,
      height: 300,
      data: { categories: ["a", "b"], series },
      otherBucket: max === undefined ? {} : { max },
    };
    return buildChart(cfg).nodes.filter((n: any) => /^seg-\d+-0$/.test(n.name ?? "")).length;
  };
  it("max defaults to 5 (Other included) and never goes below 2, as reference.md says", () => {
    expect(ref).toContain("default 5, never below 2");
    expect(drawnSeries()).toBe(5);
    expect(drawnSeries(1)).toBe(2);
    expect(drawnSeries(9)).toBe(9);
  });
});

describe("the Harvey ball element", () => {
  it("MANUAL describes a Fill slider and no size slider, as the pane has", () => {
    expect(html).toContain('id="harvey-pct"');
    expect(html).not.toContain("harvey-size");
    expect(manual).toContain("a Fill slider");
    expect(manual).not.toContain("size slider");
  });
});

describe("radar fill default", () => {
  const fill = (n: number) => {
    const series = Array.from({ length: n }, (_, i) => ({ name: `s${i}`, values: [1, 2, 3, 4, 5] }));
    const sc: any = buildChart({
      kind: "radar",
      width: 400,
      height: 300,
      data: { categories: ["a", "b", "c", "d", "e"], series },
    } as never);
    return sc.nodes.filter((x: any) => x.kind === "polygon" && /^series-/.test(x.name))[0].fillOpacity;
  };
  it("is 0.25 for one series and 0.18 for several, and reference.md says both", () => {
    expect(fill(1)).toBe(0.25);
    expect(fill(2)).toBe(0.18);
    expect(ref).toContain("default 0.25 for a single series, 0.18 for several");
  });
});

describe("Mekko widths", () => {
  it("only an `X extent` row gives explicit widths; `X` is the scatter row", () => {
    const x = sheetToData({
      cells: [
        ["", "A", "B"],
        ["X", "10", "20"],
        ["Rev", "3", "4"],
      ],
    });
    expect(x.xExtent).toBeUndefined();
    const e = sheetToData({
      cells: [
        ["", "A", "B"],
        ["X extent", "10", "20"],
        ["Rev", "3", "4"],
      ],
    });
    expect(e.xExtent).toEqual([10, 20]);
    expect(readme).toContain("name a row `X extent` to give a Mekko");
    expect(readme).not.toContain("name a row `X` or");
  });
});

describe("Gantt ISO dates", () => {
  it("the engine itself parses ISO strings in the date rows and sets data.dates", () => {
    const c: any = normalizeConfig({
      kind: "gantt",
      width: 480,
      height: 300,
      data: {
        categories: ["A"],
        series: [
          { name: "Start", values: ["2026-01-05"] },
          { name: "End", values: ["2026-01-30"] },
        ],
      },
    } as never);
    expect(c.data.dates).toBe(true);
    expect(typeof c.data.series[0].values[0]).toBe("number");
    expect(ref).not.toMatch(/interactive\s+datasheet\s+parse\s+ISO/);
    expect(ref).toContain("the engine itself parses them");
  });
});

describe("the self-test", () => {
  it("states no count, and the two picked-only scenarios MANUAL names are the ones a full run leaves out", () => {
    expect(manual).not.toMatch(/runs the twelve|One of the twelve/);
    expect(html).not.toMatch(/[Tt]he twelve things/);
    for (const [doc, name] of [
      ["Edit the chart YOU click", "edit the chart YOU click"],
      ["What makes a long run slow down", "what makes a long run slow down"],
    ]) {
      expect(manual).toContain(doc);
      expect(ROUTINE_SCENARIO_NAMES).not.toContain(name);
    }
  });

  it("whether a chart is visible is in the full run, so MANUAL must not call it picked-only", () => {
    expect(ROUTINE_SCENARIO_NAMES).toContain("the chart is actually visible");
    expect(manual).not.toMatch(/visible\*\* — the picked-only/);
  });

  it("README names the control the pane actually has", () => {
    expect(html).toContain("One file insert");
    expect(readme).toContain("**One file insert**");
    expect(readme).not.toContain("**Fast path**");
  });
});

describe("the unit label", () => {
  const kept = (kind: "stacked" | "clustered" | "line", w: number, h: number, f: number) =>
    (
      buildChart({
        ...sampleConfig(kind),
        width: w,
        height: h,
        title: "T",
        valueAxisTitle: "€m",
        style: { fontSize: f },
      } as never) as any
    ).nodes.some((n: any) => n.name === "value-axis-title");

  it("at 480x300 and larger it is kept at every font size up to 40pt", () => {
    for (const k of ["stacked", "clustered", "line"] as const)
      for (const [w, h] of [
        [480, 300],
        [640, 400],
        [960, 540],
      ])
        for (let f = 6; f <= 40; f++) expect(kept(k, w, h, f), `${k} ${w}x${h} ${f}pt`).toBe(true);
    expect(manual).toContain("keeps its unit at every font size up\nto 40pt");
  });

  it("on the frames MANUAL names it is kept one point below the stated size and dropped at it", () => {
    // [kind, width, height, first font size that drops it]. Measured by sweeping 6..60pt.
    const edges: [Parameters<typeof kept>[0], number, number, number][] = [
      ["stacked", 80, 60, 13],
      ["clustered", 80, 60, 13],
      ["line", 80, 60, 13],
      ["stacked", 300, 60, 13],
      ["clustered", 300, 60, 13],
      ["line", 300, 60, 13],
      ["stacked", 120, 90, 20],
      ["clustered", 120, 90, 20],
      ["line", 120, 90, 20],
      ["clustered", 480, 300, 41],
      ["line", 480, 300, 41],
    ];
    for (const [k, w, h, n] of edges) {
      expect(kept(k, w, h, n - 1), `${k} ${w}x${h} ${n - 1}pt is kept`).toBe(true);
      expect(kept(k, w, h, n), `${k} ${w}x${h} ${n}pt is dropped`).toBe(false);
    }
    expect(manual).toContain("(80x60 and 300x60 from 13pt, 120x90 from 20pt)");
    expect(manual).toContain("at 480x300\nfrom 41pt");
  });
});

describe("other doc claims", () => {
  it("no doc still says charts are never pictures", () => {
    for (const p of ["CLAUDE.md", "skill/SKILL.md", "README.md", "docs/MANUAL.md"])
      expect(read(p), p).not.toContain("(never pictures)");
  });

  it("types.ts no longer says image mode is a follow-up", () => {
    expect(read("src/core/types.ts")).not.toContain("ships in a follow-up");
  });

  it("WHAT-WE-KNOW's count of slide-free probe questions is the code's", () => {
    expect(NO_SLIDE_NEEDED_IDS.length).toBe(6);
    expect(read("docs/WHAT-WE-KNOW.md")).toContain("All but six of the sheet's questions");
  });
});
