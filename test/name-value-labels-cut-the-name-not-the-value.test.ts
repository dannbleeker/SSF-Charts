import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { ellipsizeName, textWidth } from "../src/core/scene";

/** A "name value" label that is too wide loses its NAME's tail, not the number a reader came for. */
describe("name-value labels keep the value", () => {
  it("ellipsizeName cuts the name, and a row with no value is cut at its end", () => {
    const s = ellipsizeName("South America region long name", "40%", 12, false, 120);
    expect(s).toMatch(/^South.*… 40%$/);
    expect(textWidth(s, 12, false)).toBeLessThanOrEqual(120);
    expect(ellipsizeName("Europe", "35%", 12, false, 300)).toBe("Europe 35%");
    expect(ellipsizeName("South America region long name", "", 12, false, 80)).toMatch(/…$/);
  });

  it("a waffle legend row too wide for a 200pt frame keeps its percentage", () => {
    const cfg = sampleConfig("waffle");
    cfg.width = 200;
    cfg.height = 200;
    cfg.data = {
      categories: ["South America region long name", "Europe", "Asia"],
      series: [{ name: "Share", values: [40, 35, 25] }],
    };
    const rows = buildChart(cfg).nodes.flatMap((n) =>
      n.kind === "text" && /^legend-label-/.test(n.name ?? "") ? [n.text] : [],
    );
    expect(rows[0]).toMatch(/… 40%$/);
    expect(rows).toHaveLength(3);
  });

  it("a cascade's remainder caption below a thin block keeps its numbers", () => {
    const cfg = sampleConfig("cascade");
    cfg.width = 300;
    cfg.height = 200;
    const drop = buildChart(cfg).nodes.find((n) => n.kind === "text" && n.name === "drop-label-1");
    expect(drop && drop.kind === "text" && drop.text).toMatch(/370 \(7\.4%\)$/);
  });
});
