/** The colour scale's bar was 90 points wide whatever the chart, and the options' boxes too narrow for their own hints. */
import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";

describe("a narrow frame", () => {
  it("keeps the colour scale's bar on the chart", () => {
    const cfg = sampleConfig("scatter");
    cfg.data.series.push({ name: "Colour", values: cfg.data.categories.map((_, i) => i) });
    const { nodes } = buildChart({ ...cfg, width: 90, height: 200 });
    const bar = nodes.filter((n) => n.kind === "rect" && n.name?.startsWith("color-legend-"));
    expect(bar.length).toBeGreaterThan(0);
    for (const n of bar) if (n.kind === "rect") expect(n.x + n.w).toBeLessThanOrEqual(91);
  });

  it("sizes each text box from its hint", () => {
    const panel = readFileSync("src/taskpane/options-panel.ts", "utf8");
    expect(panel).not.toMatch(/(?:vlValues|exInput|axTitle|nfSuffix|fnInput)\.style\.width/);
    expect(panel.match(/fitPlaceholder\(\w+\);/g)).toHaveLength(5);
  });
});
