import { describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { shapeRefusal } from "../src/taskpane/config-check";

/** The skill's scripts drew a series without its values as nothing and wrote the chart's settings with it, which the pane then refused to open. */
const good = { name: "A", values: [1, 2] };
const chart = (data: object) => ({ kind: "stacked", data });
const categories = ["a", "b"];
const REFUSED: [string, object, string][] = [
  ["no series", { categories, values: [5, 6] }, '"series" is missing'],
  ["series that is null", { categories, series: null }, '"series" is missing'],
  ["no categories", { series: [good] }, '"categories" is missing'],
  ["another spelling of values", { categories, series: [{ name: "s", data: [5, 6] }] }, "values must be a list"],
  ["one series without values", { categories, series: [good, { name: "B", value: [1, 2] }] }, 'series 2 ("B")'],
  ["a null series", { categories, series: [good, null] }, "series 2"],
  ["values as text in one series", { categories, series: [good, { name: "B", values: "1,2" }] }, 'series 2 ("B")'],
  ["a number for a series", { categories, series: [good, 5] }, "series 2"],
];
const dir = mkdtempSync(join(tmpdir(), "pc-refused-"));
const file = join(dir, "charts.json");
writeFileSync(file, JSON.stringify([...REFUSED.map(([, data]) => chart(data)), chart({ categories, series: [good] })]));

describe.each([
  ["render-pptx.mjs", "skill/scripts/render-pptx.mjs", join(dir, "out.pptx")],
  ["render-batch.mjs", "scripts/render-batch.mjs", join(dir, "svg")],
])("%s refuses what the pane refuses", (_name, script, out) => {
  const r = spawnSync(process.execPath, [script, file, out], { encoding: "utf8" });
  it.each(REFUSED.map(([what, data, says], i) => ({ what, data, says, i })))("$what", ({ data, says, i }) => {
    expect(shapeRefusal(chart(data), chart(data))).not.toBeNull();
    const line = r.stderr.split("\n").filter((l) => l.startsWith(`chart ${i + 1}:`));
    expect(line.join("\n")).toContain(says);
    expect(line.join("\n")).not.toContain("note:");
  });
  it("and writes a chart it opens", () => {
    expect(r.status).toBe(1);
    expect(shapeRefusal(chart({ categories, series: [good] }), chart({ categories, series: [good] }))).toBeNull();
    expect(r.stderr).not.toContain(`chart ${REFUSED.length + 1}:`);
  });
});
