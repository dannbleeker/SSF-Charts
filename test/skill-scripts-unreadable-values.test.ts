import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * Both shipped renderers (render-pptx.mjs, and render-batch.mjs which ships as render-svg.mjs): a value the engine cannot
 * read ("35%", "1,234", "€5", an object) is a blank cell, and the
 * scripts said nothing: three such cells were a framed empty chart with exit 0. The pane and the Excel page count them.
 * Now: a note per chart naming how many and the first; a chart with no readable value at all is bad, as "nothing was
 * drawn" is; a gantt without the rows it draws from, or with no readable date in them, is too. A readable chart is not.
 */

const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB) && readFileSync(LIB, "utf8").includes("parseDateToken")) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180_000);

const dir = mkdtempSync(join(tmpdir(), "pc-unreadable-"));
let n = 0;
const SCRIPTS = [
  ["render-pptx.mjs", "skill/scripts/render-pptx.mjs", (id: string) => join(dir, `${id}.pptx`)],
  ["render-batch.mjs", "scripts/render-batch.mjs", (id: string) => join(dir, `${id}-svg`)],
] as const;

const col = (series: unknown[], categories = ["Q1", "Q2", "Q3"]) => ({
  kind: "clustered",
  data: { categories, series },
});

/** One run per config, so a line of stderr belongs to the chart it names. */
function runAll(script: string, out: (id: string) => string, configs: unknown[]) {
  const id = `c${n++}`;
  const file = join(dir, `${id}.json`);
  writeFileSync(file, JSON.stringify(configs));
  const r = spawnSync(process.execPath, [script, file, out(id)], { encoding: "utf8" });
  const lines = r.stderr.split("\n");
  return {
    status: r.status,
    line: (i: number) => lines.filter((l) => l.startsWith(`chart ${i + 1}:`)).join("\n"),
  };
}

describe.each(SCRIPTS)("%s on value cells the engine cannot read", (_name, script, out) => {
  it("notes how many were read as blank, quotes the first with its place, and still draws the rest", () => {
    const r = runAll(script, out, [col([{ name: "Sales", values: [10, "35%", "1,234"] }])]);
    expect(r.status).toBe(0);
    const line = r.line(0);
    expect(line).toContain("note: 2 value cells read as blank");
    expect(line).toContain('the first is "35%", series 1 ("Sales"), category 2 ("Q2")');
    expect(line).toContain("numbers go in as numbers");
    expect(line).toContain("null is the deliberate blank");
  });

  it("refuses a series written without its list, which drew category names over nothing", () => {
    const one = { name: "Sales", values: [1, 2, 3] };
    const gantt = { ...col({ ...one, name: "Start" } as any), kind: "gantt" };
    const r = runAll(script, out, [col(one as any), col("Sales" as any), gantt]);
    expect(r.status).toBe(1);
    for (const i of [0, 1, 2]) expect(r.line(i)).toContain('"series" must be a list');
  });

  it("notes the cells of the 100% and X extent rows it could not read, and a row that is no list", () => {
    const one = col([{ name: "n", values: [200, 300] }], ["a", "b"]);
    const r = runAll(script, out, [
      { ...one, kind: "stacked100", data: { ...one.data, hundredPercent: ["1,000", "1,000"] }, title: false },
      { ...one, kind: "mekko", data: { ...one.data, xExtent: ["1,000", "9,000"] } },
      { ...one, data: { ...one.data, hundredPercent: 1000 } },
      { ...one, data: { ...one.data, hundredPercent: [1000, 1000, 1000] } },
    ]);
    expect(r.status).toBe(0);
    expect(r.line(0)).toContain('"1,000", "hundredPercent", category 1');
    expect(r.line(1)).toContain('"1,000", "xExtent", category 1');
    expect(r.line(2)).toContain('1000, "hundredPercent" (not a list)');
    expect(r.line(3)).toContain('"hundredPercent" has 3 values for 2 categories');
  });

  it("names categories written as one text", () => {
    const r = runAll(script, out, [col([{ name: "S", values: [1, 2, 3] }], "Q1,Q2,Q3" as any)]);
    expect(r.status).toBe(1);
    expect(r.line(0)).toContain('"categories" is "Q1,Q2,Q3", not a list');
    expect(r.line(0)).not.toContain("value cell");
  });

  it("says how to write a date it could not read", () => {
    const row = (name: string, values: unknown[]) => ({ name, values });
    const gantt = {
      ...col([row("Start", ["2026-01-05", "1/5/2026", null]), row("End", ["2026-02-05", "2026-03-01", null])]),
      kind: "gantt",
    };
    const r = runAll(script, out, [gantt]);
    expect(r.line(0)).toContain('the first is "1/5/2026"');
    expect(r.line(0)).toContain("dates go in as ISO dates");
  });

  it("names a category that is an object by what it holds", () => {
    const r = runAll(script, out, [
      col([{ name: "Sales", values: [10, "35%", 3] }], ["Q1", { text: "Q2" }, "Q3"] as string[]),
    ]);
    expect(r.line(0)).toContain('category 2 ({"text":"Q2"})');
    expect(r.line(0)).not.toContain("[object Object]");
  });

  it("offers UK and EL only on a map that has them", () => {
    const tiles = (map?: string) => ({
      kind: "tilemap",
      ...(map ? { map } : {}),
      data: { categories: ["UK", "DE", "FR", "XX"], series: [{ name: "S", values: [1, 2, 3, 4] }] },
    });
    const r = runAll(script, out, [tiles("eu"), tiles("europe")]);
    expect(r.line(0)).toContain('"UK", "XX"');
    expect(r.line(0)).not.toContain("UK and EL work");
    expect(r.line(1)).toContain("UK and EL work");
  });

  it("counts null as a deliberate blank and says nothing of it", () => {
    const r = runAll(script, out, [col([{ name: "S", values: [10, null, 30] }])]);
    expect(r.status).toBe(0);
    expect(r.line(0)).toBe("");
  });

  it("says nothing of a string that spells a number the engine reads, and nothing of a Gantt ISO date", () => {
    const gantt = {
      kind: "gantt",
      data: {
        categories: ["Plan", "Build"],
        series: [
          { name: "Start", values: ["2026-01-01", "2026-02-01"] },
          { name: "End", values: ["2026-01-31", "2026-03-01"] },
        ],
      },
    };
    const r = runAll(script, out, [col([{ name: "S", values: ["10", " 2.5 ", "1e2"] }]), gantt]);
    expect(r.status).toBe(0);
    expect(r.line(0)).toBe("");
    expect(r.line(1)).toBe("");
  });

  it("refuses a chart whose every value is unreadable (three strings in a clustered chart), naming the first", () => {
    const r = runAll(script, out, [col([{ name: "S", values: ["35%", "1,234", "€5"] }])]);
    expect(r.status).toBe(1);
    expect(r.line(0)).toContain("none of the chart's values could be read: 3 value cells read as blank");
    expect(r.line(0)).toContain('"35%"');
  });

  it("refuses an object cell, a series that is a string, and values that is no list", () => {
    const r = runAll(script, out, [
      col([{ name: "S", values: [{ v: 1 }, { v: 2 }, { v: 3 }] }]),
      col(["Sales"]),
      col([{ name: "S", values: "10, 20, 30" }]),
    ]);
    expect(r.status).toBe(1);
    expect(r.line(0)).toContain('the first is {"v":1}, series 1 ("S"), category 1 ("Q1")');
    expect(r.line(1)).toContain('"Sales" (a series must be an object with name and values), series 1');
    expect(r.line(2)).toContain('"10, 20, 30" (values must be a list), series 1 ("S")');
  });

  it("does not fail a chart that has some readable value, or one given no values at all", () => {
    const r = runAll(script, out, [
      col([{ name: "S", values: ["35%", 4, "1,234"] }]),
      col([{ name: "S", values: [null, null] }]),
    ]);
    expect(r.line(0)).not.toContain("none of the chart's values");
    expect(r.line(0)).toContain("note: 2 value cells");
    expect(r.line(1)).not.toContain("could be read");
  });

  it("refuses a gantt with none of the rows it draws from, naming the rows it has", () => {
    const r = runAll(script, out, [
      {
        kind: "gantt",
        data: {
          categories: ["Plan"],
          series: [
            { name: "Begin", values: [1] },
            { name: "Finish", values: [5] },
          ],
        },
      },
    ]);
    expect(r.status).toBe(1);
    expect(r.line(0)).toContain(
      'a gantt needs series named Start and End (or Milestone), and its series are: "Begin", "Finish"',
    );
  });

  it("refuses a gantt whose Start and End hold no readable date, and only notes one whose End is readable", () => {
    const rows = (start: unknown[], end: unknown[]) => ({
      kind: "gantt",
      data: {
        categories: ["Plan", "Build"],
        series: [
          { name: "Start", values: start },
          { name: "End", values: end },
        ],
      },
    });
    const r = runAll(script, out, [
      rows(["tomorrow", "soon"], ["next week", "later"]),
      rows(["tomorrow", "2026-02-01"], ["2026-01-31", "2026-03-01"]),
    ]);
    expect(r.status).toBe(1);
    expect(r.line(0)).toContain("none of the dates in the Start, End and Milestone rows could be read");
    expect(r.line(1)).toContain("note: 1 value cell read as blank");
    expect(r.line(1)).not.toContain("none of");
  });
});
