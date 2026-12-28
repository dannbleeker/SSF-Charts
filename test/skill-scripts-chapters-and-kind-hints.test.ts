import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * Both shipped renderers:
 * - an agenda chapter that is an object ({"title":"Intro"}) printed "[object Object]" on the slide: it is refused, naming
 *   its position, as an unknown kind is; text and numbers are chapters;
 * - the words an agent writes most for a kind ("bar chart", "pie chart", "pareto", "stacked bar"...) now name the kind
 *   that is really the right one, and the option that makes it so where the kind alone is not.
 */

const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB) && readFileSync(LIB, "utf8").includes("parseDateToken")) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180_000);

const dir = mkdtempSync(join(tmpdir(), "pc-chapters-"));
let n = 0;
const SCRIPTS = [
  ["render-pptx.mjs", "skill/scripts/render-pptx.mjs", (id: string) => join(dir, `${id}.pptx`)],
  ["render-batch.mjs", "scripts/render-batch.mjs", (id: string) => join(dir, `${id}-svg`)],
] as const;

function runAll(script: string, out: (id: string) => string, configs: unknown[]) {
  const id = `c${n++}`;
  const file = join(dir, `${id}.json`);
  writeFileSync(file, JSON.stringify(configs));
  const r = spawnSync(process.execPath, [script, file, out(id)], { encoding: "utf8" });
  const lines = r.stderr.split("\n");
  return { status: r.status, line: (i: number) => lines.filter((l) => l.startsWith(`chart ${i + 1}:`)).join("\n") };
}

const HINTS: [string, string][] = [
  ["bar chart", 'did you mean "clustered"?'],
  ["Column Chart", 'did you mean "clustered"?'],
  ["bars", 'did you mean "clustered"?'],
  ["line chart", 'did you mean "line"?'],
  ["pie chart", 'did you mean "pie"?'],
  ["donut chart", 'did you mean "doughnut"?'],
  ["scatter plot", 'did you mean "scatter"?'],
  ["stacked bar", 'did you mean "stacked" with "horizontal": true?'],
  ["stacked column", 'did you mean "stacked"?'],
  ["marimekko", 'did you mean "mekko"?'],
  ["pareto", 'did you mean "clustered" with "pareto": true?'],
  ["spider", 'did you mean "radar"?'],
  ["candle", 'did you mean "candlestick"?'],
  ["histogram", 'did you mean "clustered"?'],
];

describe.each(SCRIPTS)("%s", (_name, script, out) => {
  it("says which entries a chart holds no room for, and what an entry that is no chart is", () => {
    const names = Array.from({ length: 4200 }, (_, i) => `c${i}`);
    const data = { categories: names, series: [{ name: "S", values: names.map((_, i) => i) }] };
    const r = runAll(script, out, [{ kind: "line", data }, 1]);
    expect(r.line(0)).toContain('note: only the first 4096 of 4200 entries of "categories" are drawn');
    expect(r.line(1)).toContain("1 is not a chart");
  }, 60_000);

  it("refuses an agenda chapter that is no text or number, naming its position", () => {
    const r = runAll(script, out, [
      { kind: "agenda", chapters: ["Context", { title: "Intro" }, "Wrap"] },
      { kind: "agenda", chapters: ["A", null] },
      { kind: "agenda", chapters: ["Context", 2026, "Wrap"] },
    ]);
    expect(r.status).toBe(1);
    expect(r.line(0)).toContain('chapter 2 is {"title":"Intro"}, not text');
    expect(r.line(1)).toContain("chapter 2 is null, not text");
    expect(r.line(2)).toBe("");
  });

  it("names the right kind (and option) for the words written most", () => {
    const r = runAll(
      script,
      out,
      HINTS.map(([kind]) => ({ kind })),
    );
    expect(r.status).toBe(1);
    HINTS.forEach(([kind, hint], i) => {
      expect(r.line(i), kind).toContain(hint);
    });
  });
});
