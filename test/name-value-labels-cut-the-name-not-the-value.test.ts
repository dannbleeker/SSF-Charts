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

  /** Every width from 0 to 260pt, so no cut can hide between the ones a test thought of. */
  const sweep = (name: string, value: string): string[] =>
    Array.from({ length: 261 }, (_, w) => ellipsizeName(name, value, 12, false, w));

  it("never cuts inside a number in the name", () => {
    const rows = sweep("Revenue 1234567 total", "12%");
    // A cut after the whole figure is fine; a cut inside it ("Revenue 123…") is another number.
    expect(rows.filter((r) => /\d…/.test(r) && !/\b1234567…/.test(r))).toEqual([]);
    expect(rows.some((r) => /^Revenue… 12%$/.test(r))).toBe(true);
  });

  it("never splits a flag or a joined emoji in the name", () => {
    const flags = sweep("🇩🇰🇸🇪🇳🇴 Nordic region sales", "9%");
    for (const r of flags) {
      const before = r.split("…")[0].match(/[\u{1F1E6}-\u{1F1FF}]/gu) ?? [];
      expect(before.length % 2, r).toBe(0);
    }
    const family = sweep("Team 👨‍👩‍👧 region sales", "9%");
    expect(family.filter((r) => /\u200d…/.test(r))).toEqual([]);
  });

  it("keeps the mark a right-to-left name's ellipsis carries", () => {
    const rows = sweep("مبيعات المنطقة الشمالية", "9%").filter((r) => r.includes("…") && r.endsWith(" 9%"));
    expect(rows.length).toBeGreaterThan(0);
    for (const r of rows) {
      expect(r).toMatch(/[\u0600-\u06ff]…\u200f 9%$/);
    }
  });

  it("never leaves a row with a value and no name", () => {
    const rows = sweep("Alpha beta gamma", "12%");
    expect(rows.filter((r) => r && !/^A/.test(r))).toEqual([]);
  });

  it("a narrow Mekko column says its name, also where its share finds no room", () => {
    const cats = ["Europe", "Americas", "China", "India", "Africa", "Nordics", "Benelux"];
    const cfg = {
      ...sampleConfig("mekko"),
      width: 480,
      height: 300,
      data: {
        categories: cats,
        series: [
          { name: "A", values: [60, 50, 30, 8, 6, 5, 4] },
          { name: "B", values: [40, 30, 20, 7, 5, 4, 3] },
        ],
      },
    };
    const said = buildChart(cfg).nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []));
    for (const c of cats) expect(said.some((s) => s.startsWith(c.slice(0, 2)))).toBe(true);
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
